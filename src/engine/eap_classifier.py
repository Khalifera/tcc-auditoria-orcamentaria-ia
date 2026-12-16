"""Classificador de itens na EAP Residencial Padronizada (10 macroetapas — NBR 12721)."""

from __future__ import annotations

import re
import unicodedata
from typing import Literal

from pydantic import BaseModel, Field

from src.ingestion.models import NormalizedBudgetItem, NormalizedWorkbook
from src.knowledge.loader import BaseLogicaServicos, load_base_logica


def _norm(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    plain = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", plain).strip().lower()


def _item_value(item: NormalizedBudgetItem) -> float:
    if item.total_com_bdi is not None:
        return item.total_com_bdi
    if item.total_sem_bdi is not None:
        return item.total_sem_bdi
    if item.quantidade is not None:
        pu = item.preco_unitario_com_bdi if item.preco_unitario_com_bdi is not None else item.preco_unitario_sem_bdi
        if pu is not None:
            return round(item.quantidade * pu, 2)
    return 0.0


class EAPClassifiedItem(BaseModel):
    item_numero: str | None = None
    codigo: str | None = None
    descricao: str
    eap_codigo: str | None = None
    eap_nome: str | None = None
    fase_macro: Literal["inicial", "intermediaria", "final"] | None = None
    status_classificacao: Literal["classificado", "nao_classificado", "ambiguo"] = "classificado"
    valor_brl: float
    confianca: float = Field(..., ge=0.0, le=1.0)
    palavra_chave_match: str | None = None


class EAPGroupSummary(BaseModel):
    codigo: str
    nome: str
    fase_macro: Literal["inicial", "intermediaria", "final"]
    qtd_itens: int = 0
    total_brl: float = 0.0
    participacao_pct: float = 0.0
    peso_tipico_min_pct: float
    peso_tipico_max_pct: float


class EAPClassificationReport(BaseModel):
    arquivo: str
    total_geral_brl: float
    itens_classificados: list[EAPClassifiedItem] = Field(default_factory=list)
    resumo_grupos: list[EAPGroupSummary] = Field(default_factory=list)
    qtd_itens_nao_classificados: int = 0
    valor_nao_classificado_brl: float = 0.0

    def get_group(self, codigo: str) -> EAPGroupSummary | None:
        norm_code = codigo.strip().zfill(2)
        for g in self.resumo_grupos:
            if g.codigo == norm_code:
                return g
        return None


class EAPClassifier:
    """Classifica itens orçamentários nas 10 macroetapas da EAP residencial."""

    def __init__(self, base_logica: BaseLogicaServicos | None = None) -> None:
        self.base_logica = base_logica or load_base_logica()

    def classify_item(self, item: NormalizedBudgetItem) -> EAPClassifiedItem:
        desc_norm = _norm(item.descricao)
        group_norm = _norm(item.grupo_origem or "")

        best_group = None
        best_score = 0.0
        second_score = 0.0
        best_kw: str | None = None

        for grupo in self.base_logica.eap_residencial:
            score = 0.0
            matched_kw: str | None = None
            for kw in grupo.palavras_chave:
                kw_norm = _norm(kw)
                if not kw_norm:
                    continue
                is_compound = " " in kw_norm
                # Match exato na descrição tem peso maior (compostos específicos ganham bônus extra)
                if re.search(rf"\b{re.escape(kw_norm)}", desc_norm):
                    pts = (6.5 if is_compound else 3.0) + min(2.0, len(kw_norm) / 10.0)
                    score += pts
                    if matched_kw is None or len(kw_norm) > len(matched_kw):
                        matched_kw = kw
                elif kw_norm in desc_norm:
                    score += 3.0 if is_compound else 1.5
                    if matched_kw is None:
                        matched_kw = kw

                if group_norm and kw_norm in group_norm:
                    score += 3.5
                    if matched_kw is None:
                        matched_kw = kw

            if score > best_score:
                second_score = best_score
                best_score = score
                best_group = grupo
                best_kw = matched_kw
            elif score > second_score:
                second_score = score

        # Sem evidência textual não há classificação. Empates próximos também
        # ficam pendentes para revisão humana, em vez de escolher arbitrariamente.
        if best_group is None or best_score < 1.5:
            status = "nao_classificado"
            best_group = None
        elif best_score - second_score < 1.0:
            status = "ambiguo"
            best_group = None
        else:
            status = "classificado"

        confianca = min(0.98, 0.45 + 0.12 * best_score) if status == "classificado" else 0.0
        return EAPClassifiedItem(
            item_numero=item.item_numero,
            codigo=item.codigo,
            descricao=item.descricao,
            eap_codigo=best_group.codigo if best_group else None,
            eap_nome=best_group.nome if best_group else None,
            fase_macro=best_group.fase_macro if best_group else None,
            status_classificacao=status,
            valor_brl=round(_item_value(item), 2),
            confianca=round(confianca, 2),
            palavra_chave_match=best_kw,
        )

    def classify_workbook(self, workbook: NormalizedWorkbook) -> EAPClassificationReport:
        classified = [self.classify_item(item) for item in workbook.itens]
        total_geral = round(sum(c.valor_brl for c in classified), 2)

        by_code: dict[str, list[EAPClassifiedItem]] = {g.codigo: [] for g in self.base_logica.eap_residencial}
        for c in classified:
            if c.eap_codigo in by_code:
                by_code[c.eap_codigo].append(c)

        summaries: list[EAPGroupSummary] = []
        for g in self.base_logica.eap_residencial:
            items_g = by_code[g.codigo]
            tot_g = round(sum(i.valor_brl for i in items_g), 2)
            part = round((tot_g / total_geral) * 100.0, 2) if total_geral > 0 else 0.0
            summaries.append(
                EAPGroupSummary(
                    codigo=g.codigo,
                    nome=g.nome,
                    fase_macro=g.fase_macro,
                    qtd_itens=len(items_g),
                    total_brl=tot_g,
                    participacao_pct=part,
                    peso_tipico_min_pct=g.peso_tipico_min_pct,
                    peso_tipico_max_pct=g.peso_tipico_max_pct,
                )
            )

        return EAPClassificationReport(
            arquivo=workbook.arquivo,
            total_geral_brl=total_geral,
            itens_classificados=classified,
            resumo_grupos=summaries,
            qtd_itens_nao_classificados=sum(
                item.status_classificacao != "classificado" for item in classified
            ),
            valor_nao_classificado_brl=round(
                sum(
                    item.valor_brl
                    for item in classified
                    if item.status_classificacao != "classificado"
                ),
                2,
            ),
        )


def classify_eap(workbook: NormalizedWorkbook) -> EAPClassificationReport:
    """Atalho funcional para classificar todos os itens na EAP de 10 macroetapas."""
    return EAPClassifier().classify_workbook(workbook)
