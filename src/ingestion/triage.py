"""Passo 0 — Triagem de Maturidade do Documento (Modo A vs. Modo B).

Classifica qualquer `NormalizedWorkbook` em:
- `MODO_A_ANALITICO`: orçamento estruturado com itens, unidades, quantitativos e preços unitários.
- `MODO_B_SIMPLIFICADO`: proposta simplificada / preço global / texto corrido de empreiteiro informal.
"""

from __future__ import annotations

from src.ingestion.models import NormalizedWorkbook, TriageResult

_LUMP_SUM_UNITS = {"VB", "VERBA", "GL", "GLOBAL", "CJ", "CONJ"}


def classify_triage(workbook: NormalizedWorkbook) -> TriageResult:
    """Determina se o documento entra no Modo A (Analítico) ou Modo B (Simplificado)."""
    items = workbook.itens
    total = len(items)

    if total == 0:
        return TriageResult(
            modo="MODO_B_SIMPLIFICADO",
            confianca=0.95,
            motivos=[
                "Nenhum item orçamentário tabular estruturado foi detectado; documento será tratado como checklist de escopo (EAP 10 grupos + R01–R18)."
            ],
            possui_codigos_referencia=False,
            possui_quantitativos_e_unidades=False,
            possui_precos_unitarios=False,
            total_itens_estruturados=0,
        )

    with_code = sum(1 for i in items if i.codigo)
    with_qty_unit = sum(
        1
        for i in items
        if i.quantidade is not None
        and i.unidade is not None
        and i.unidade.upper() not in _LUMP_SUM_UNITS
    )
    with_unit_price = sum(
        1
        for i in items
        if i.preco_unitario_sem_bdi is not None or i.preco_unitario_com_bdi is not None
    )

    ratio_code = with_code / total
    ratio_qty_unit = with_qty_unit / total
    ratio_pu = with_unit_price / total

    possui_codigos = ratio_code >= 0.3
    possui_qtd_un = ratio_qty_unit >= 0.5
    possui_pu = ratio_pu >= 0.5

    motivos: list[str] = []
    if total >= 3 and possui_qtd_un and possui_pu:
        motivos.append(
            f"{total} itens estruturados encontrados ({with_qty_unit}/{total} com unidade/quantidade técnica e {with_unit_price}/{total} com preço unitário)."
        )
        if possui_codigos:
            motivos.append(f"{with_code}/{total} itens possuem código de referência (SINAPI/próprio).")
        conf = min(0.99, 0.75 + 0.15 * ratio_pu + 0.09 * ratio_code)
        return TriageResult(
            modo="MODO_A_ANALITICO",
            confianca=round(conf, 2),
            motivos=motivos,
            possui_codigos_referencia=possui_codigos,
            possui_quantitativos_e_unidades=possui_qtd_un,
            possui_precos_unitarios=possui_pu,
            total_itens_estruturados=total,
        )

    if total < 3:
        motivos.append(f"Apenas {total} item(ns) estruturado(s) encontrado(s) — insuficiente para auditoria analítica completa.")
    if not possui_qtd_un:
        motivos.append(
            f"Baixa incidência de unidades e quantitativos técnicos ({with_qty_unit}/{total}); predominância de verba/preço global."
        )
    if not possui_pu:
        motivos.append(f"Preços unitários ausentes na maioria dos itens ({with_unit_price}/{total}).")

    return TriageResult(
        modo="MODO_B_SIMPLIFICADO",
        confianca=0.88,
        motivos=motivos,
        possui_codigos_referencia=possui_codigos,
        possui_quantitativos_e_unidades=possui_qtd_un,
        possui_precos_unitarios=possui_pu,
        total_itens_estruturados=total,
    )
