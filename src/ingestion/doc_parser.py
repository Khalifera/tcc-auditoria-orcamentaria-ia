"""Camada 1 — Extrator de Documentos PDF (multipáginas) e DOCX.

Extrai tabelas orçamentárias multipáginas em PDF (padrão OrçaFascio/FNDE e
propostas residenciais) usando `pdfplumber`, além de seções textuais de
memoriais descritivos e propostas em PDF e Word (`python-docx`).
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import docx
import pdfplumber

from src.ingestion.excel_parser import (
    _detect_column_map,
    _header_score,
    _is_total_label,
    _parse_number,
)
from src.ingestion.models import (
    NormalizedBudgetItem,
    NormalizedDocumentSection,
    NormalizedWorkbook,
)

_BDI_TEXT_RE = re.compile(r"\bbdi\b[^\d%]{0,25}(\d+(?:[.,]\d+)?)\s*%", re.IGNORECASE)


def _clean_cell_text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _extract_bdi_from_text(text: str) -> float | None:
    match = _BDI_TEXT_RE.search(text)
    if not match:
        return None
    val = _parse_number(match.group(1))
    if val is not None and 0 < val <= 100:
        return round(val, 4)
    return None


def _row_to_budget_item(
    row: list[str],
    col_map: dict[str, int],
    *,
    current_group: str | None,
    page_num: int | None,
) -> tuple[NormalizedBudgetItem | None, str | None]:
    desc_idx = col_map.get("descricao")
    if desc_idx is None or desc_idx >= len(row):
        return None, current_group

    desc = _clean_cell_text(row[desc_idx])
    if not desc or _is_total_label(desc):
        return None, current_group

    def _get(field: str) -> str:
        c_idx = col_map.get(field)
        if c_idx is None or c_idx >= len(row):
            return ""
        return _clean_cell_text(row[c_idx])

    mapped_cols = set(col_map.values())

    def _get_number_with_adjacent_fallback(field: str) -> float | None:
        val = _parse_number(_get(field))
        if val is not None:
            return val
        c_idx = col_map.get(field)
        if c_idx is not None and c_idx - 1 >= 0 and (c_idx - 1) not in mapped_cols and (c_idx - 1) < len(row):
            return _parse_number(_clean_cell_text(row[c_idx - 1]))
        return None

    qtd = _parse_number(_get("quantidade"))
    pu_sem = _parse_number(_get("preco_unitario_sem_bdi"))
    pu_com = _parse_number(_get("preco_unitario_com_bdi"))
    tot_sem = _get_number_with_adjacent_fallback("total_sem_bdi")
    tot_com = _get_number_with_adjacent_fallback("total_com_bdi")
    unidade = _get("unidade").upper() or None
    codigo = _get("codigo") or None
    banco = _get("banco").upper() or None
    item_num = _get("item_numero") or None

    # Linha de cabeçalho de etapa/grupo dentro da tabela
    if unidade is None and qtd is None and pu_sem is None and pu_com is None:
        new_group = f"{item_num} - {desc}" if item_num else desc
        return None, new_group

    item = NormalizedBudgetItem(
        item_numero=item_num,
        codigo=codigo,
        banco=banco,
        descricao=desc,
        unidade=unidade,
        quantidade=qtd,
        preco_unitario_sem_bdi=pu_sem,
        preco_unitario_com_bdi=pu_com,
        total_sem_bdi=tot_sem,
        total_com_bdi=tot_com,
        grupo_origem=current_group,
        pagina_origem=page_num,
    )
    return item, current_group


def parse_pdf_document(path: Path | str, *, max_pages: int | None = None) -> NormalizedWorkbook:
    """Extrai tabelas orçamentárias multipáginas e texto estruturado de um PDF."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Arquivo PDF não encontrado: {file_path}")

    items: list[NormalizedBudgetItem] = []
    sections: list[NormalizedDocumentSection] = []
    active_col_map: dict[str, int] = {}
    current_group: str | None = None
    bdi_pct: float | None = None

    with pdfplumber.open(file_path) as pdf:
        pages = pdf.pages[:max_pages] if max_pages is not None else pdf.pages
        for page_idx, page in enumerate(pages, start=1):
            text = (page.extract_text() or "").strip()
            if text:
                sections.append(
                    NormalizedDocumentSection(
                        titulo=f"Página {page_idx}",
                        conteudo=text,
                        pagina=page_idx,
                    )
                )
                if bdi_pct is None:
                    bdi_pct = _extract_bdi_from_text(text)

            tables = page.extract_tables() or []
            for table in tables:
                for raw_row in table:
                    if not raw_row:
                        continue
                    cleaned = [_clean_cell_text(c) for c in raw_row]
                    if not any(cleaned):
                        continue

                    candidate_map = _detect_column_map(cleaned)
                    if _header_score(candidate_map) >= 5 and "descricao" in candidate_map:
                        active_col_map = candidate_map
                        continue

                    if active_col_map:
                        item, current_group = _row_to_budget_item(
                            cleaned,
                            active_col_map,
                            current_group=current_group,
                            page_num=page_idx,
                        )
                        if item is not None:
                            items.append(item)

    total_sem = round(sum(i.total_sem_bdi for i in items if i.total_sem_bdi is not None), 2) if any(
        i.total_sem_bdi is not None for i in items
    ) else None
    total_com = round(sum(i.total_com_bdi for i in items if i.total_com_bdi is not None), 2) if any(
        i.total_com_bdi is not None for i in items
    ) else None

    return NormalizedWorkbook(
        arquivo=file_path.name,
        tipo_arquivo="pdf",
        itens=items,
        secoes_texto=sections,
        total_sem_bdi_extraido=total_sem,
        total_com_bdi_extraido=total_com,
        bdi_declarado_pct=bdi_pct,
    )


def parse_docx_document(path: Path | str) -> NormalizedWorkbook:
    """Extrai seções por título e eventuais tabelas orçamentárias de um arquivo DOCX."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Arquivo DOCX não encontrado: {file_path}")

    doc = docx.Document(str(file_path))
    sections: list[NormalizedDocumentSection] = []
    current_title = "Introdução"
    buffer: list[str] = []
    bdi_pct: float | None = None

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        style_name = (para.style.name or "").lower() if para.style else ""
        if bdi_pct is None:
            bdi_pct = _extract_bdi_from_text(text)

        if "heading" in style_name or "título" in style_name or "titulo" in style_name:
            if buffer:
                sections.append(NormalizedDocumentSection(titulo=current_title, conteudo="\n".join(buffer)))
                buffer = []
            current_title = text
        else:
            buffer.append(text)

    if buffer:
        sections.append(NormalizedDocumentSection(titulo=current_title, conteudo="\n".join(buffer)))

    items: list[NormalizedBudgetItem] = []
    current_group: str | None = None

    for table in doc.tables:
        active_col_map: dict[str, int] = {}
        for row in table.rows:
            cleaned = [_clean_cell_text(cell.text) for cell in row.cells]
            if not any(cleaned):
                continue
            candidate_map = _detect_column_map(cleaned)
            if _header_score(candidate_map) >= 5 and "descricao" in candidate_map:
                active_col_map = candidate_map
                continue
            if active_col_map:
                item, current_group = _row_to_budget_item(
                    cleaned,
                    active_col_map,
                    current_group=current_group,
                    page_num=None,
                )
                if item is not None:
                    items.append(item)

    total_sem = round(sum(i.total_sem_bdi for i in items if i.total_sem_bdi is not None), 2) if any(
        i.total_sem_bdi is not None for i in items
    ) else None
    total_com = round(sum(i.total_com_bdi for i in items if i.total_com_bdi is not None), 2) if any(
        i.total_com_bdi is not None for i in items
    ) else None

    return NormalizedWorkbook(
        arquivo=file_path.name,
        tipo_arquivo="docx",
        itens=items,
        secoes_texto=sections,
        total_sem_bdi_extraido=total_sem,
        total_com_bdi_extraido=total_com,
        bdi_declarado_pct=bdi_pct,
    )
