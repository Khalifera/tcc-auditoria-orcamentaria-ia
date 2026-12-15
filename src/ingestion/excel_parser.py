"""Camada 1 — Parser Tabular Universal (Excel em modo duplo + CSV).

Lê todas as abas (inclusive ocultas), extrai valores e fórmulas em paralelo,
poda linhas/colunas vazias ou zeradas de template, detecta cabeçalhos de
orçamento e preserva anomalias de data para auditoria na Camada 2.
"""

from __future__ import annotations

import csv
import datetime as dt
import re
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from src.ingestion.models import (
    CellDateAnomaly,
    NormalizedBudgetItem,
    NormalizedRow,
    NormalizedSheet,
    NormalizedWorkbook,
)


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _norm_header(value: Any) -> str:
    if value is None:
        return ""
    text = _strip_accents(str(value)).lower()
    text = re.sub(r"[^a-z0-9/%]+", " ", text).strip()
    return text


def _parse_number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, (dt.date, dt.datetime)):
        return None
    text = str(value).strip()
    if not text or text.startswith("#"):
        return None
    text = text.replace("R$", "").replace("%", "").replace(" ", "")
    if not text or text in {"-", "--"}:
        return None
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _serialize_cell(value: Any) -> Any:
    if isinstance(value, dt.datetime):
        return value.isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    return value


def _is_meaningful_cell(value: Any, formula: str | None = None) -> bool:
    if formula and formula.startswith("="):
        return True
    if value is None:
        return False
    if isinstance(value, bool):
        return True
    if isinstance(value, (int, float)):
        return value != 0
    if isinstance(value, (dt.date, dt.datetime)):
        return True
    text = str(value).strip()
    if not text or text in {"0", "0,00", "0.00", "-"}:
        return False
    return True


def _detect_column_map(header_cells: list[Any]) -> dict[str, int]:
    """Mapeia nomes de colunas do cabeçalho de orçamento para índices 0-based."""
    col_map: dict[str, int] = {}
    for idx, raw in enumerate(header_cells):
        h = _norm_header(raw)
        if not h:
            continue
        if h in {"item", "n", "no", "num", "numero", "indice"}:
            if "item_numero" not in col_map:
                col_map["item_numero"] = idx
            elif h == "item" and "descricao" not in col_map:
                col_map["descricao"] = idx
        elif h in {"bdi", "bdi %", "bdi pct"}:
            col_map.setdefault("bdi_item_pct", idx)
        elif any(tok in h for tok in ("codigo", "cod ", "cod.", "sinapi")) or h == "cod":
            col_map.setdefault("codigo", idx)
        elif any(tok in h for tok in ("banco", "fonte", "base", "origem")):
            col_map.setdefault("banco", idx)
        elif any(tok in h for tok in ("descricao", "discriminacao", "servico", "especificacao", "insumo")):
            col_map.setdefault("descricao", idx)
        elif h in {"un", "und", "unid", "unidade", "u m", "um"} or "unidade" in h:
            col_map.setdefault("unidade", idx)
        elif any(tok in h for tok in ("quant", "qtd", "qtde")):
            col_map.setdefault("quantidade", idx)
        elif any(tok in h for tok in ("unit", "pu", "p u", "custo unit", "preco unit", "valor unit")):
            if "com bdi" in h or "c/ bdi" in h or "c/bdi" in h:
                col_map["preco_unitario_com_bdi"] = idx
            elif "sem bdi" in h or "s/ bdi" in h or "s/bdi" in h:
                col_map["preco_unitario_sem_bdi"] = idx
            else:
                col_map.setdefault("preco_unitario_sem_bdi", idx)
        elif "total" in h or "valor global" in h or "parcial" in h:
            if "com bdi" in h or "c/ bdi" in h or "c/bdi" in h:
                col_map["total_com_bdi"] = idx
            elif "sem bdi" in h or "s/ bdi" in h or "s/bdi" in h:
                col_map["total_sem_bdi"] = idx
            else:
                if "total_sem_bdi" not in col_map:
                    col_map["total_sem_bdi"] = idx
                elif "taxa" not in h:
                    col_map.setdefault("total_com_bdi", idx)

    # Recombina cabeçalhos partidos em células adjacentes (comum em PDFs exportados do Excel, ex.: 'To' + 'tal (R$)')
    mapped_indices: set[int] = set(col_map.values())
    for idx in range(1, len(header_cells)):
        if idx in mapped_indices or (idx - 1) in mapped_indices:
            continue
        h_prev = _norm_header(header_cells[idx - 1])
        h_curr = _norm_header(header_cells[idx])
        if not h_prev or not h_curr:
            continue
        joined = f"{h_prev}{h_curr}"
        if "total" in joined or "valor global" in joined:
            if "com bdi" in joined or "c/ bdi" in joined or "c/bdi" in joined:
                col_map.setdefault("total_com_bdi", idx)
            elif "sem bdi" in joined or "s/ bdi" in joined or "s/bdi" in joined:
                col_map.setdefault("total_sem_bdi", idx)
            else:
                if "total_sem_bdi" not in col_map:
                    col_map["total_sem_bdi"] = idx
                else:
                    col_map.setdefault("total_com_bdi", idx)
            mapped_indices.add(idx)

    # Em tabelas padrão brasileiras (Valor Unit | Valor Unit c/ BDI | Total), a coluna única 'Total' é com BDI
    if "preco_unitario_com_bdi" in col_map and "total_com_bdi" not in col_map and "total_sem_bdi" in col_map:
        tot_hdr = _norm_header(header_cells[col_map["total_sem_bdi"]])
        if "sem bdi" not in tot_hdr and "s/ bdi" not in tot_hdr and "s/bdi" not in tot_hdr:
            col_map["total_com_bdi"] = col_map.pop("total_sem_bdi")

    return col_map


def _header_score(col_map: dict[str, int]) -> int:
    score = 0
    if "descricao" in col_map:
        score += 3
    if "unidade" in col_map:
        score += 2
    if "quantidade" in col_map:
        score += 2
    if "preco_unitario_sem_bdi" in col_map or "preco_unitario_com_bdi" in col_map:
        score += 2
    if "total_sem_bdi" in col_map or "total_com_bdi" in col_map:
        score += 2
    if "codigo" in col_map:
        score += 2
    if "item_numero" in col_map:
        score += 1
    return score


def _extract_bdi_from_rows(rows: list[NormalizedRow]) -> float | None:
    bdi_pattern = re.compile(r"\bbdi\b", re.IGNORECASE)
    pct_inline = re.compile(r"bdi[^\d]{0,20}(\d+(?:[.,]\d+)?)\s*%", re.IGNORECASE)
    for row in rows:
        for idx, val in enumerate(row.valores):
            if val is None:
                continue
            text = str(val).strip()
            match = pct_inline.search(text)
            if match:
                parsed = _parse_number(match.group(1))
                if parsed is not None and 3.0 <= parsed <= 80.0:
                    return round(parsed, 4)
            if bdi_pattern.search(text):
                for offset in (1, 2, 3):
                    if idx + offset < len(row.valores):
                        num = _parse_number(row.valores[idx + offset])
                        if num is None or num <= 0:
                            continue
                        if 0.03 <= num <= 0.80:
                            return round(num * 100.0, 4)
                        if 1.03 <= num <= 1.80:
                            return round((num - 1.0) * 100.0, 4)
                        if 3.0 <= num <= 80.0:
                            return round(num, 4)
    return None


def _is_total_label(text: str) -> bool:
    norm = _norm_header(text)
    return any(
        norm.startswith(prefix)
        for prefix in ("total", "subtotal", "sub total", "total geral", "valor total", "custo direto")
    )


def _extract_items_from_sheet(
    sheet: NormalizedSheet,
) -> tuple[list[NormalizedBudgetItem], int, dict[str, int]]:
    best_row_idx = -1
    best_score = 0
    best_map: dict[str, int] = {}

    for idx, row in enumerate(sheet.linhas[:40]):
        col_map = _detect_column_map(row.valores)
        score = _header_score(col_map)
        if score > best_score:
            best_score = score
            best_row_idx = idx
            best_map = col_map

    if best_score < 5 or "descricao" not in best_map:
        return [], -1, {}

    # Detecta coluna de código SINAPI sem cabeçalho à esquerda quando a coluna 'Código' contém números de item (1.1, 2.3...)
    mapped_cols = set(best_map.values())
    if 0 not in mapped_cols and "codigo" in best_map and best_map["codigo"] > 0:
        sample_rows = sheet.linhas[best_row_idx + 1 : best_row_idx + 40]
        col0_sinapi_hits = 0
        cod_dotted_hits = 0
        cod_idx = best_map["codigo"]
        for r in sample_rows:
            if len(r.valores) > 0 and r.valores[0] is not None:
                s0 = str(r.valores[0]).strip()
                if s0.endswith(".0") and s0[:-2].isdigit():
                    s0 = s0[:-2]
                if s0.isdigit() and 4 <= len(s0) <= 7:
                    col0_sinapi_hits += 1
            if len(r.valores) > cod_idx and r.valores[cod_idx] is not None:
                sc = str(r.valores[cod_idx]).strip()
                if re.match(r"^\d+\.\d+(?:\.\d+)?$", sc):
                    cod_dotted_hits += 1
        if col0_sinapi_hits >= 3 and cod_dotted_hits >= 3:
            best_map.setdefault("item_numero", cod_idx)
            best_map["codigo"] = 0

    items: list[NormalizedBudgetItem] = []
    current_group: str | None = None

    for row in sheet.linhas[best_row_idx + 1 :]:
        vals = row.valores
        desc_idx = best_map["descricao"]
        raw_desc = vals[desc_idx] if desc_idx < len(vals) else None
        desc = str(raw_desc).strip() if raw_desc is not None else ""
        if not desc:
            continue
        if _is_total_label(desc):
            continue

        def _get(field: str) -> Any:
            c_idx = best_map.get(field)
            if c_idx is None or c_idx >= len(vals):
                return None
            return vals[c_idx]

        def _get_formula(field: str) -> str | None:
            c_idx = best_map.get(field)
            if c_idx is None:
                return None
            return row.formulas.get(c_idx)

        qtd = _parse_number(_get("quantidade"))
        pu_sem = _parse_number(_get("preco_unitario_sem_bdi"))
        pu_com = _parse_number(_get("preco_unitario_com_bdi"))
        tot_sem = _parse_number(_get("total_sem_bdi"))
        tot_com = _parse_number(_get("total_com_bdi"))
        bdi_item_raw = _parse_number(_get("bdi_item_pct"))
        if bdi_item_raw is not None:
            bdi_item_pct = round(bdi_item_raw * 100.0, 4) if 0 < bdi_item_raw <= 1.0 else round(bdi_item_raw, 4)
        else:
            bdi_item_pct = None
        unidade_raw = _get("unidade")
        unidade = str(unidade_raw).strip().upper() if unidade_raw is not None and str(unidade_raw).strip() else None
        codigo_raw = _get("codigo")
        codigo = str(codigo_raw).strip() if codigo_raw is not None and str(codigo_raw).strip() else None
        if codigo and codigo.endswith(".0") and codigo[:-2].isdigit():
            codigo = codigo[:-2]
        item_num_raw = _get("item_numero")
        item_num = str(item_num_raw).strip() if item_num_raw is not None and str(item_num_raw).strip() else None
        banco_raw = _get("banco")
        banco = str(banco_raw).strip().upper() if banco_raw is not None and str(banco_raw).strip() else None

        # Detecta linha de cabeçalho de grupo (sem unidade e sem quantidade/PU)
        if unidade is None and qtd is None and pu_sem is None and pu_com is None:
            current_group = f"{item_num} - {desc}" if item_num else desc
            continue

        formulas: dict[str, str] = {}
        for field in (
            "quantidade",
            "preco_unitario_sem_bdi",
            "preco_unitario_com_bdi",
            "total_sem_bdi",
            "total_com_bdi",
        ):
            f = _get_formula(field)
            if f:
                formulas[field] = f

        items.append(
            NormalizedBudgetItem(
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
                bdi_item_pct=bdi_item_pct,
                grupo_origem=current_group,
                aba_origem=sheet.nome,
                linha_origem=row.linha_excel,
                formulas=formulas,
            )
        )

    return items, best_row_idx, best_map


def parse_excel_workbook(path: Path | str) -> NormalizedWorkbook:
    """Ingere planilha Excel em modo duplo (valores + fórmulas) incluindo abas ocultas."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Arquivo Excel não encontrado: {file_path}")

    wb_val = openpyxl.load_workbook(file_path, data_only=True)
    wb_frm = openpyxl.load_workbook(file_path, data_only=False)

    normalized_sheets: list[NormalizedSheet] = []
    hidden_sheets: list[str] = []
    bdi_pct: float | None = None

    try:
        for sheet_name in wb_val.sheetnames:
            ws_val = wb_val[sheet_name]
            ws_frm = wb_frm[sheet_name]
            state = getattr(ws_val, "sheet_state", "visible") or "visible"
            is_visible = state == "visible"
            if not is_visible:
                hidden_sheets.append(sheet_name)

            max_row = ws_val.max_row or 0
            max_col = ws_val.max_column or 0

            raw_rows: list[tuple[int, list[Any], dict[int, str]]] = []
            used_col_indices: set[int] = set()
            date_anomalies: list[CellDateAnomaly] = []

            for r_idx in range(1, max_row + 1):
                row_vals: list[Any] = []
                row_formulas: dict[int, str] = {}
                row_has_data = False

                for c_idx in range(1, max_col + 1):
                    v = ws_val.cell(r_idx, c_idx).value
                    f_raw = ws_frm.cell(r_idx, c_idx).value
                    formula = f_raw if isinstance(f_raw, str) and f_raw.startswith("=") else None

                    if _is_meaningful_cell(v, formula):
                        row_has_data = True
                        used_col_indices.add(c_idx - 1)
                    if formula:
                        row_formulas[c_idx - 1] = formula
                    row_vals.append(v)

                if row_has_data:
                    raw_rows.append((r_idx, row_vals, row_formulas))

            kept_cols = sorted(used_col_indices)
            col_remap = {orig: new for new, orig in enumerate(kept_cols)}

            clean_rows: list[NormalizedRow] = []
            for r_idx, row_vals, row_formulas in raw_rows:
                pruned_vals: list[Any] = []
                pruned_formulas: dict[int, str] = {}
                row_context_parts: list[str] = []

                for orig_col in kept_cols:
                    cell_val = row_vals[orig_col]
                    new_col = col_remap[orig_col]
                    if orig_col in row_formulas:
                        pruned_formulas[new_col] = row_formulas[orig_col]
                    if cell_val is not None and not isinstance(cell_val, (dt.date, dt.datetime)):
                        row_context_parts.append(str(cell_val)[:40])
                    pruned_vals.append(_serialize_cell(cell_val))

                row_context = " | ".join(row_context_parts[:4])
                is_schedule_sheet = any(
                    tok in _norm_header(sheet_name)
                    for tok in ("cronograma", "calendario", "agenda", "gantt", "prazo", "medicao")
                )
                if not is_schedule_sheet:
                    for orig_col in kept_cols:
                        cell_val = row_vals[orig_col]
                        if isinstance(cell_val, (dt.date, dt.datetime)):
                            # Ignora linhas de metadados de data (ex.: "Data de emissão")
                            if not any(tok in _norm_header(row_context) for tok in ("data", "emissao", "vigencia", "mes")):
                                coord = f"{get_column_letter(orig_col + 1)}{r_idx}"
                                date_anomalies.append(
                                    CellDateAnomaly(
                                        aba=sheet_name,
                                        celula=coord,
                                        linha=r_idx,
                                        coluna=orig_col + 1,
                                        valor_iso=cell_val.isoformat(),
                                        contexto_linha=row_context,
                                    )
                                )

                clean_rows.append(
                    NormalizedRow(
                        linha_excel=r_idx,
                        valores=pruned_vals,
                        formulas=pruned_formulas,
                    )
                )

            sheet_bdi = _extract_bdi_from_rows(clean_rows)
            if sheet_bdi is not None and (bdi_pct is None or "bdi" in _norm_header(sheet_name)):
                bdi_pct = sheet_bdi

            normalized_sheets.append(
                NormalizedSheet(
                    nome=sheet_name,
                    sheet_state=state,
                    visivel=is_visible,
                    linhas_originais=max_row,
                    colunas_originais=max_col,
                    linhas_uteis=len(clean_rows),
                    colunas_uteis=len(kept_cols),
                    colunas_mantidas_indices=[c + 1 for c in kept_cols],
                    cabecalho=[],
                    linhas=clean_rows,
                    celulas_com_data_suspeita=date_anomalies,
                )
            )
    finally:
        wb_val.close()
        wb_frm.close()

    # Seleciona a aba principal de orçamento (priorizando visíveis e com mais itens estruturados)
    best_sheet_name: str | None = None
    best_items: list[NormalizedBudgetItem] = []
    best_rank = (-1, -1)

    for sheet in normalized_sheets:
        items, header_idx, _ = _extract_items_from_sheet(sheet)
        if header_idx >= 0:
            sheet.cabecalho = [str(v) if v is not None else "" for v in sheet.linhas[header_idx].valores]
        is_budget_name = any(tok in _norm_header(sheet.nome) for tok in ("orcamento", "planilha", "sintetico", "proposta"))
        rank = (1 if (sheet.visivel and items) else 0, len(items) + (5 if is_budget_name and items else 0))
        if items and rank > best_rank:
            best_rank = rank
            best_sheet_name = sheet.nome
            best_items = items

    total_sem = round(sum(i.total_sem_bdi for i in best_items if i.total_sem_bdi is not None), 2) if any(
        i.total_sem_bdi is not None for i in best_items
    ) else None
    total_com = round(sum(i.total_com_bdi for i in best_items if i.total_com_bdi is not None), 2) if any(
        i.total_com_bdi is not None for i in best_items
    ) else None

    return NormalizedWorkbook(
        arquivo=file_path.name,
        tipo_arquivo="xlsx",
        abas=normalized_sheets,
        abas_ocultas=hidden_sheets,
        aba_orcamento_principal=best_sheet_name,
        itens=best_items,
        total_sem_bdi_extraido=total_sem,
        total_com_bdi_extraido=total_com,
        bdi_declarado_pct=bdi_pct,
    )


def parse_csv_budget(path: Path | str) -> NormalizedWorkbook:
    """Ingere planilha orçamentária em CSV (detecta automaticamente delimitador ';' ou ',')."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Arquivo CSV não encontrado: {file_path}")

    raw_text = file_path.read_text(encoding="utf-8-sig")
    sample = raw_text[:2048]
    delimiter = ";" if sample.count(";") >= sample.count(",") else ","

    rows_raw = list(csv.reader(raw_text.splitlines(), delimiter=delimiter))
    clean_rows: list[NormalizedRow] = []
    for idx, r in enumerate(rows_raw, start=1):
        if any(_is_meaningful_cell(c) for c in r):
            clean_rows.append(NormalizedRow(linha_excel=idx, valores=r))

    sheet = NormalizedSheet(
        nome=file_path.stem,
        sheet_state="visible",
        visivel=True,
        linhas_originais=len(rows_raw),
        colunas_originais=max((len(r) for r in rows_raw), default=0),
        linhas_uteis=len(clean_rows),
        colunas_uteis=max((len(r.valores) for r in clean_rows), default=0),
        linhas=clean_rows,
    )
    items, header_idx, _ = _extract_items_from_sheet(sheet)
    if header_idx >= 0:
        sheet.cabecalho = [str(v) for v in sheet.linhas[header_idx].valores]

    bdi_pct = _extract_bdi_from_rows(clean_rows)
    total_sem = round(sum(i.total_sem_bdi for i in items if i.total_sem_bdi is not None), 2) if any(
        i.total_sem_bdi is not None for i in items
    ) else None
    total_com = round(sum(i.total_com_bdi for i in items if i.total_com_bdi is not None), 2) if any(
        i.total_com_bdi is not None for i in items
    ) else None

    return NormalizedWorkbook(
        arquivo=file_path.name,
        tipo_arquivo="csv",
        abas=[sheet],
        aba_orcamento_principal=sheet.nome if items else None,
        itens=items,
        total_sem_bdi_extraido=total_sem,
        total_com_bdi_extraido=total_com,
        bdi_declarado_pct=bdi_pct,
    )
