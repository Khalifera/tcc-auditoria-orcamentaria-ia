"""Camada 2 — Motor Determinístico de Auditoria (Python Puro, Zero Alucinação).

Executa as 10 verificações determinísticas gerais (`DET-01` a `DET-10`) guiadas
pela Base Lógica de Serviços (`base_logica_servicos.json`) e consultas ao
índice SQLite do SINAPI-PR, com custo de API igual a R$ 0,00.
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter, defaultdict

from src.engine.models import (
    CERTAINTY_LABELS,
    AuditFinding,
    CertaintyCode,
    CurvaABCItem,
    CurvaABCResult,
    DeterministicAuditReport,
    Severity,
)
from src.ingestion.excel_parser import _detect_column_map, _header_score, _is_total_label, _parse_number
from src.ingestion.models import NormalizedBudgetItem, NormalizedWorkbook
from src.knowledge.loader import (
    BaseLogicaServicos,
    SinapiItem,
    SinapiReferenceLoader,
    SinapiRegime,
    load_base_logica,
)

_EXCEL_ERRORS = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}

_UNIT_ALIASES: dict[str, str] = {
    "M²": "M2",
    "M2": "M2",
    "M³": "M3",
    "M3": "M3",
    "UN": "UN",
    "UD": "UN",
    "UND": "UN",
    "UNID": "UN",
    "UNIDADE": "UN",
    "PÇ": "UN",
    "PC": "UN",
    "M": "M",
    "ML": "M",
    "MT": "M",
    "KG": "KG",
    "H": "H",
    "HR": "H",
    "CJ": "CJ",
    "CONJ": "CJ",
    "VB": "VB",
    "VERBA": "VB",
    "GL": "VB",
    "L": "L",
    "LT": "L",
    "T": "T",
    "TON": "T",
    "MES": "MES",
    "MÊS": "MES",
}

_EXCLUSION_TARGET_TERMS: dict[str, tuple[str, ...]] = {
    "vidro": ("vidro", "envidracamento"),
    "poste": ("poste", "padrao de entrada"),
    "contramarco": ("contramarco",),
    "andaime": ("andaime", "plataforma"),
    "tampao": ("tampao", "tampa de ferro", "tampa de concreto"),
    "ferragem": ("ferragem", "fechadura", "dobradica"),
    "protecao_mecanica": ("protecao mecanica", "contrapiso de protecao", "argamassa de protecao"),
}


def _norm_text(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    plain = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", plain).strip().lower()


def _norm_unit(unit: str | None) -> str | None:
    if not unit:
        return None
    cleaned = unit.strip().upper().replace(".", "")
    return _UNIT_ALIASES.get(cleaned, cleaned)


def _tokens(text: str) -> set[str]:
    norm = _norm_text(text)
    words = re.findall(r"[a-z0-9]+", norm)
    stopwords = {"de", "da", "do", "das", "dos", "em", "com", "para", "por", "ou", "e", "a", "o", "no", "na"}
    return {w for w in words if len(w) > 1 and w not in stopwords}


def _jaccard(a: set[str], b: set[str]) -> float:
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def _item_location(item: NormalizedBudgetItem) -> str | None:
    if item.aba_origem and item.linha_origem:
        return f"{item.aba_origem}!L{item.linha_origem}"
    if item.pagina_origem:
        return f"PDF!P{item.pagina_origem}"
    return item.aba_origem


def _item_effective_total(item: NormalizedBudgetItem) -> float:
    if item.total_com_bdi is not None:
        return item.total_com_bdi
    if item.total_sem_bdi is not None:
        return item.total_sem_bdi
    if item.quantidade is not None:
        pu = item.preco_unitario_com_bdi if item.preco_unitario_com_bdi is not None else item.preco_unitario_sem_bdi
        if pu is not None:
            return round(item.quantidade * pu, 2)
    return 0.0


class DeterministicAuditor:
    """Executor determinístico das regras DET-01 a DET-10 (Camada 2)."""

    def __init__(
        self,
        *,
        base_logica: BaseLogicaServicos | None = None,
        sinapi_loader: SinapiReferenceLoader | None = None,
        uf: str = "PR",
        regime: SinapiRegime = "sem_desoneracao",
    ) -> None:
        self.base_logica = base_logica or load_base_logica()
        self.sinapi_loader = sinapi_loader or SinapiReferenceLoader()
        self.uf = uf.strip().upper()
        self.regime = regime

    def audit(self, workbook: NormalizedWorkbook) -> DeterministicAuditReport:
        findings: list[AuditFinding] = []
        counter = 0

        def add_finding(
            *,
            regra_codigo: str,
            titulo: str,
            descricao: str,
            grau_certeza: CertaintyCode,
            severidade: Severity,
            evidencia_literal: str,
            item_id: str | None = None,
            aba_celula: str | None = None,
            estimativa_risco_brl: float | None = None,
            pergunta_negociacao: str | None = None,
        ) -> None:
            nonlocal counter
            counter += 1
            findings.append(
                AuditFinding(
                    id=f"F-{counter:03d}",
                    regra_codigo=regra_codigo,
                    titulo=titulo,
                    descricao=descricao,
                    grau_certeza=grau_certeza,
                    grau_certeza_rotulo=CERTAINTY_LABELS[grau_certeza],
                    severidade=severidade,
                    item_id=item_id,
                    aba_celula=aba_celula,
                    evidencia_literal=evidencia_literal,
                    estimativa_risco_brl=round(estimativa_risco_brl, 2) if estimativa_risco_brl is not None else None,
                    pergunta_negociacao=pergunta_negociacao,
                    camada_origem="CAMADA_2_DETERMINISTICA",
                )
            )

        sinapi_cache: dict[str, SinapiItem | None] = {}
        for item in workbook.itens:
            if item.codigo and item.codigo not in sinapi_cache:
                sinapi_cache[item.codigo] = self.sinapi_loader.lookup_code(
                    item.codigo, uf=self.uf, regime=self.regime
                )

        # Executa todas as verificações determinísticas
        self._check_det01_math_and_formulas(workbook, add_finding)
        self._check_det02_dimensional_and_sinapi(workbook, sinapi_cache, add_finding)
        self._check_det03_duplicate_or_swapped_codes(workbook, add_finding)
        self._check_det04_excel_date_anomalies(workbook, add_finding)
        self._check_det05_memory_links_and_formula_errors(workbook, add_finding)
        self._check_det06_electrical_balance(workbook, add_finding)
        self._check_det07_literal_sinapi_exclusions(workbook, sinapi_cache, add_finding)
        bdi_efetivo_global = self._check_det08_bdi_and_tax_regime(workbook, add_finding)
        curva_abc = self._check_det09_curva_abc(workbook, add_finding)
        self._check_det10_structural_integrity(workbook, add_finding)

        total_sem = round(
            sum(
                (
                    i.total_sem_bdi
                    if i.total_sem_bdi is not None
                    else (
                        i.quantidade * i.preco_unitario_sem_bdi
                        if i.quantidade is not None and i.preco_unitario_sem_bdi is not None
                        else 0.0
                    )
                )
                for i in workbook.itens
            ),
            2,
        )
        total_com = round(
            sum(
                (
                    i.total_com_bdi
                    if i.total_com_bdi is not None
                    else (
                        i.quantidade * i.preco_unitario_com_bdi
                        if i.quantidade is not None and i.preco_unitario_com_bdi is not None
                        else 0.0
                    )
                )
                for i in workbook.itens
            ),
            2,
        )

        resumo_regra = dict(Counter(f.regra_codigo for f in findings))
        resumo_sev = dict(Counter(f.severidade for f in findings))

        return DeterministicAuditReport(
            arquivo=workbook.arquivo,
            modo_triagem=workbook.triagem.modo if workbook.triagem else None,
            uf_referencia=self.uf,
            regime_referencia=self.regime,
            total_itens_analisados=len(workbook.itens),
            total_sem_bdi_recalculado=total_sem,
            total_com_bdi_recalculado=total_com,
            bdi_declarado_pct=workbook.bdi_declarado_pct,
            bdi_efetivo_global_pct=bdi_efetivo_global,
            achados=findings,
            curva_abc=curva_abc,
            resumo_por_regra=resumo_regra,
            resumo_por_severidade=resumo_sev,
        )

    # ------------------------------------------------------------------
    # DET-01: Integridade matemática e fórmulas
    # ------------------------------------------------------------------
    def _check_det01_math_and_formulas(self, wb: NormalizedWorkbook, add_finding) -> None:
        items = wb.itens
        for item in items:
            if item.quantidade is not None and item.preco_unitario_sem_bdi is not None and item.total_sem_bdi is not None:
                expected = item.quantidade * item.preco_unitario_sem_bdi
                diff = abs(item.total_sem_bdi - expected)
                tol = max(0.05, 0.002 * abs(expected))
                if diff > tol:
                    add_finding(
                        regra_codigo="DET-01",
                        titulo="Divergência aritmética em Total sem BDI",
                        descricao=(
                            f"Item '{item.descricao}' apresenta Qtd ({item.quantidade}) × PU s/ BDI "
                            f"({item.preco_unitario_sem_bdi:.2f}) = R$ {expected:.2f}, mas o total informado é R$ {item.total_sem_bdi:.2f}."
                        ),
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Qtd={item.quantidade} * PU={item.preco_unitario_sem_bdi} != Total={item.total_sem_bdi}",
                        estimativa_risco_brl=diff,
                        pergunta_negociacao="Por que o valor total deste item diverge da multiplicação direta de Quantidade × Preço Unitário?",
                    )

            if item.quantidade is not None and item.preco_unitario_com_bdi is not None and item.total_com_bdi is not None:
                expected = item.quantidade * item.preco_unitario_com_bdi
                diff = abs(item.total_com_bdi - expected)
                tol = max(0.05, 0.002 * abs(expected))
                if diff > tol:
                    add_finding(
                        regra_codigo="DET-01",
                        titulo="Divergência aritmética em Total com BDI",
                        descricao=(
                            f"Item '{item.descricao}' apresenta Qtd ({item.quantidade}) × PU c/ BDI "
                            f"({item.preco_unitario_com_bdi:.2f}) = R$ {expected:.2f}, mas o total informado é R$ {item.total_com_bdi:.2f}."
                        ),
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Qtd={item.quantidade} * PU_BDI={item.preco_unitario_com_bdi} != Total_BDI={item.total_com_bdi}",
                        estimativa_risco_brl=diff,
                        pergunta_negociacao="O total com BDI deste item foi sobrescrito manualmente? Solicitar recálculo por fórmula.",
                    )

        # Verifica células de total sobrescritas estaticamente em Excel quando a maioria usa fórmula
        if wb.tipo_arquivo == "xlsx" and len(items) >= 3:
            for field in ("total_sem_bdi", "total_com_bdi"):
                populated = [i for i in items if getattr(i, field) is not None]
                with_formula = [i for i in populated if field in i.formulas]
                if len(populated) >= 3 and len(with_formula) / len(populated) >= 0.5:
                    for item in populated:
                        if field not in item.formulas:
                            add_finding(
                                regra_codigo="DET-01",
                                titulo="Valor estático sobrescrito em coluna calculada por fórmula",
                                descricao=(
                                    f"No item '{item.descricao}', o campo '{field}' está digitado como valor estático "
                                    f"({getattr(item, field):.2f}) enquanto a maioria das linhas da aba usa fórmula."
                                ),
                                grau_certeza="GC1_ERRO_COMPROVADO",
                                severidade="media",
                                item_id=item.item_numero or item.codigo,
                                aba_celula=_item_location(item),
                                evidencia_literal=f"{field}={getattr(item, field)} sem fórmula em aba com fórmulas ativas",
                                pergunta_negociacao="Por que o total deste item foi digitado manualmente em vez de usar a fórmula padrão da planilha?",
                            )

    # ------------------------------------------------------------------
    # DET-02: Consistência dimensional e faixa de PU vs. SINAPI-PR
    # ------------------------------------------------------------------
    def _check_det02_dimensional_and_sinapi(
        self,
        wb: NormalizedWorkbook,
        sinapi_cache: dict[str, SinapiItem | None],
        add_finding,
    ) -> None:
        ratio_min = self.base_logica.parametros_gerais.sinapi_lookup.desvio_preco_alerta_ratio_min
        ratio_max = self.base_logica.parametros_gerais.sinapi_lookup.desvio_preco_alerta_ratio_max

        for item in wb.itens:
            item_unit = _norm_unit(item.unidade)
            sinapi = sinapi_cache.get(item.codigo) if item.codigo else None
            unit_flagged = False

            if sinapi is not None:
                ref_unit = _norm_unit(sinapi.unidade)
                if item_unit and ref_unit and item_unit != ref_unit:
                    unit_flagged = True
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Inconsistência dimensional frente à unidade oficial SINAPI-PR",
                        descricao=(
                            f"Item '{item.descricao}' (código {item.codigo}) está lançado em '{item_unit}', "
                            f"mas a referência oficial SINAPI-{self.uf} ({sinapi.competencia}) exige '{ref_unit}'."
                        ),
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Código {item.codigo}: planilha='{item_unit}' vs SINAPI-{self.uf}='{ref_unit}' ({sinapi.descricao[:60]})",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao=f"O quantitativo e o preço unitário do item {item.codigo} estão realmente na unidade '{ref_unit}' exigida pelo SINAPI?",
                    )
                elif (
                    sinapi.custo_unitario
                    and sinapi.custo_unitario > 0
                    and item.preco_unitario_sem_bdi
                    and item.preco_unitario_sem_bdi > 0
                ):
                    ratio = item.preco_unitario_sem_bdi / sinapi.custo_unitario
                    if ratio < ratio_min or ratio > ratio_max:
                        qtd = item.quantidade or 1.0
                        risk = abs(item.preco_unitario_sem_bdi - sinapi.custo_unitario) * qtd
                        is_under = ratio < ratio_min
                        add_finding(
                            regra_codigo="DET-02",
                            titulo=(
                                "Subprecificação severa / anomalia de ordem de grandeza vs. SINAPI-PR"
                                if is_under
                                else "Sobrepreço unitário relevante vs. SINAPI-PR"
                            ),
                            descricao=(
                                f"Item '{item.descricao}' (código {item.codigo}) tem PU s/ BDI de R$ {item.preco_unitario_sem_bdi:.2f}, "
                                f"equivalente a {ratio * 100:.1f}% do custo SINAPI-{self.uf} ({sinapi.competencia}: R$ {sinapi.custo_unitario:.2f}/{ref_unit})."
                            ),
                            grau_certeza="GC1_ERRO_COMPROVADO" if (ratio < 0.25) else "GC3_DISTORCAO_COMERCIAL",
                            severidade="critica" if (ratio < 0.25 or ratio > 2.5) else "alta",
                            item_id=item.item_numero or item.codigo,
                            aba_celula=_item_location(item),
                            evidencia_literal=f"PU={item.preco_unitario_sem_bdi:.2f} vs SINAPI-{self.uf}={sinapi.custo_unitario:.2f} (razão={ratio:.2f}x)",
                            estimativa_risco_brl=risk,
                            pergunta_negociacao=f"Qual a justificativa técnica/comercial para o preço unitário de R$ {item.preco_unitario_sem_bdi:.2f} frente à referência SINAPI-PR de R$ {sinapi.custo_unitario:.2f}?",
                        )

            # Heurística geral de unidade vs. serviço (quando não flagrado pelo SINAPI)
            if not unit_flagged and item_unit:
                norm_desc = _norm_text(item.descricao)
                if ("concreto usinado" in norm_desc or "concretagem" in norm_desc) and "piso" not in norm_desc and item_unit == "M2":
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Unidade incompatível com serviço de concretagem",
                        descricao=f"Serviço '{item.descricao}' está lançado em 'M2', quando concreto estrutural deve ser quantificado em 'M3'.",
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Descrição='{item.descricao}' | Unidade='{item_unit}' (esperado: M3)",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao="O volume de concreto foi convertido corretamente para m³ ou foi faturado por área (m²)?",
                    )
                elif ("laje pre-moldada" in norm_desc or "laje premoldada" in norm_desc) and item_unit == "KG":
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Unidade incompatível com laje pré-moldada",
                        descricao=f"Serviço '{item.descricao}' está lançado em 'KG', quando laje pré-moldada deve ser medida em 'M2'.",
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Descrição='{item.descricao}' | Unidade='{item_unit}' (esperado: M2)",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao="Confirmar se a laje pré-moldada está quantificada em m² de área de cobertura/piso.",
                    )
                elif any(k in norm_desc for k in ("rodape", "calha", "rufo")) and item_unit in {"M2", "M3"}:
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Unidade incompatível com serviço linear (rodapé/calha/rufo)",
                        descricao=f"Serviço '{item.descricao}' está lançado em '{item_unit}', quando elementos lineares devem ser medidos em 'M' (metro linear).",
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Descrição='{item.descricao}' | Unidade='{item_unit}' (esperado: M)",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao="Confirmar se houve erro de unidade (M2/M3 em vez de M) ou troca de descrição do item.",
                    )
                elif (
                    any(
                        k in norm_desc
                        for k in (
                            "impermeabilizacao",
                            "manta asfaltica",
                            "pintura",
                            "repintura",
                            "piso vinilico",
                            "piso ceramico",
                            "porcelanato",
                            "contrapiso",
                            "revestimento ceramico",
                        )
                    )
                    and item_unit == "KG"
                ):
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Unidade incompatível com serviço de superfície (lançado em KG)",
                        descricao=f"Serviço '{item.descricao}' está lançado em 'KG', quando serviços de superfície/impermeabilização devem ser medidos em 'M2'.",
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="critica",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Descrição='{item.descricao}' | Unidade='{item_unit}' (esperado: M2)",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao="Confirmar a unidade correta (m²) e a memória de cálculo do serviço lançado em KG.",
                    )
                elif item_unit == "VB" and item.quantidade is not None and item.quantidade > 1.01:
                    add_finding(
                        regra_codigo="DET-02",
                        titulo="Verba (VB) lançada com quantidade superior a 1",
                        descricao=f"Serviço '{item.descricao}' usa unidade global 'VB' com quantidade {item.quantidade:g}, o que compromete a rastreabilidade de medição.",
                        grau_certeza="GC3_DISTORCAO_COMERCIAL",
                        severidade="media",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"Unidade='VB' | Quantidade={item.quantidade:g}",
                        estimativa_risco_brl=_item_effective_total(item),
                        pergunta_negociacao="Qual o critério objetivo de medição para a verba multiplicada por mais de 1 unidade?",
                    )

            # Checagem de teto de custo de material declarado na própria descrição vs. PU implícito
            eff_tot = _item_effective_total(item)
            if item.quantidade and item.quantidade > 0 and eff_tot > 0:
                eff_pu = item.preco_unitario_sem_bdi or (eff_tot / item.quantidade)
                cap_match = re.search(r"(?:ate|max(?:imo)?)\s*r\$\s*(\d+(?:[.,]\d+)?)", _norm_text(item.descricao))
                if cap_match:
                    cap_val = _parse_number(cap_match.group(1))
                    if cap_val and cap_val > 0 and eff_pu > 4.0 * cap_val:
                        add_finding(
                            regra_codigo="DET-02",
                            titulo="Preço unitário implícito muito acima do teto de material declarado na descrição",
                            descricao=(
                                f"Item '{item.descricao}' declara teto de material de R$ {cap_val:.2f}/{item_unit or 'un'}, "
                                f"mas apresenta preço unitário implícito de R$ {eff_pu:.2f}/{item_unit or 'un'} ({eff_pu / cap_val:.1f}x o teto)."
                            ),
                            grau_certeza="GC3_DISTORCAO_COMERCIAL",
                            severidade="alta",
                            item_id=item.item_numero or item.codigo,
                            aba_celula=_item_location(item),
                            evidencia_literal=f"PU implícito=R$ {eff_pu:.2f} vs teto declarado=R$ {cap_val:.2f}",
                            estimativa_risco_brl=eff_tot,
                            pergunta_negociacao="Apresentar a composição de mão de obra, insumos e BDI que justifique o preço unitário muito acima do teto de material declarado.",
                        )

        # Inconsistência de unidade para o mesmo serviço dentro do próprio orçamento (ex.: M2 vs VB)
        units_by_desc: dict[str, dict[str, list[NormalizedBudgetItem]]] = defaultdict(lambda: defaultdict(list))
        for item in wb.itens:
            u = _norm_unit(item.unidade)
            nd = _norm_text(item.descricao)
            if u and nd:
                units_by_desc[nd][u].append(item)
        for nd, unit_map in units_by_desc.items():
            if len(unit_map) >= 2 and "VB" in unit_map:
                unidades_str = " vs ".join(sorted(unit_map.keys()))
                sample = next(iter(unit_map.values()))[0]
                add_finding(
                    regra_codigo="DET-02",
                    titulo="Mesmo serviço quantificado com unidades incompatíveis na planilha",
                    descricao=(
                        f"O serviço '{sample.descricao}' aparece lançado com unidades distintas ({unidades_str}) no mesmo orçamento, "
                        f"dificultando a conferência de quantitativos e medições."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade="media",
                    item_id=sample.item_numero or sample.codigo,
                    aba_celula=_item_location(sample),
                    evidencia_literal=f"'{sample.descricao[:55]}' em {unidades_str}",
                    pergunta_negociacao="Padronizar a unidade de medição deste serviço em todo o orçamento.",
                )

    # ------------------------------------------------------------------
    # DET-03: Códigos SINAPI repetidos/trocados, duplicidades e divergência de PU
    # ------------------------------------------------------------------
    def _check_det03_duplicate_or_swapped_codes(self, wb: NormalizedWorkbook, add_finding) -> None:
        by_code: dict[str, list[NormalizedBudgetItem]] = defaultdict(list)
        for item in wb.itens:
            if item.codigo and any(ch.isdigit() for ch in item.codigo):
                by_code[item.codigo].append(item)

        flagged_pairs: set[tuple[int, int]] = set()
        for code, group in by_code.items():
            if len(group) < 2:
                continue
            for idx_a in range(len(group)):
                for idx_b in range(idx_a + 1, len(group)):
                    a, b = group[idx_a], group[idx_b]
                    sim = _jaccard(_tokens(a.descricao), _tokens(b.descricao))
                    if sim < 0.35:
                        add_finding(
                            regra_codigo="DET-03",
                            titulo="Código SINAPI repetido para descrições incompatíveis",
                            descricao=(
                                f"O código '{code}' é utilizado para '{a.descricao}' e também para '{b.descricao}' "
                                f"(similaridade textual de {sim * 100:.0f}%), indicando possível código trocado."
                            ),
                            grau_certeza="GC1_ERRO_COMPROVADO",
                            severidade="alta",
                            item_id=f"{a.item_numero or code} / {b.item_numero or code}",
                            aba_celula=f"{_item_location(a)} & {_item_location(b)}",
                            evidencia_literal=f"Código {code}: '{a.descricao[:50]}' vs '{b.descricao[:50]}'",
                            estimativa_risco_brl=abs(_item_effective_total(a) - _item_effective_total(b)),
                            pergunta_negociacao=f"Por que o mesmo código {code} foi atribuído a dois serviços distintos? Confirmar composição real de cada item.",
                        )
                    elif sim >= 0.85 and _norm_unit(a.unidade) == _norm_unit(b.unidade):
                        pair_key = (id(a), id(b))
                        flagged_pairs.add(pair_key)
                        add_finding(
                            regra_codigo="DET-03",
                            titulo="Item duplicado na planilha orçamentária",
                            descricao=(
                                f"O item '{a.descricao}' (código {code}) aparece repetido em múltiplas linhas "
                                f"({_item_location(a)} e {_item_location(b)}), com risco de cobrança em duplicidade."
                            ),
                            grau_certeza="GC3_DISTORCAO_COMERCIAL",
                            severidade="alta",
                            item_id=b.item_numero or code,
                            aba_celula=f"{_item_location(a)} & {_item_location(b)}",
                            evidencia_literal=f"Duplicidade exata do código {code} ('{a.descricao[:55]}')",
                            estimativa_risco_brl=min(_item_effective_total(a), _item_effective_total(b)),
                            pergunta_negociacao=f"O serviço '{a.descricao}' foi lançado em duplicidade ou corresponde a frentes/pavimentos distintos?",
                        )

        # Varredura geral independente de código SINAPI (essencial para propostas Modo B / Curva ABC)
        items = wb.itens
        for idx_a in range(len(items)):
            a = items[idx_a]
            tot_a = _item_effective_total(a)
            unit_a = _norm_unit(a.unidade)
            toks_a = _tokens(a.descricao)
            norm_a = _norm_text(a.descricao)
            for idx_b in range(idx_a + 1, len(items)):
                b = items[idx_b]
                if (id(a), id(b)) in flagged_pairs or (id(b), id(a)) in flagged_pairs:
                    continue
                tot_b = _item_effective_total(b)
                unit_b = _norm_unit(b.unidade)
                if not unit_a or unit_a != unit_b:
                    continue
                same_qty = (
                    a.quantidade is not None
                    and b.quantidade is not None
                    and abs(a.quantidade - b.quantidade) <= 0.01
                )
                same_tot = tot_a > 0 and tot_b > 0 and abs(tot_a - tot_b) <= max(0.5, 0.005 * max(tot_a, tot_b))
                if not (same_qty and same_tot):
                    continue

                norm_b = _norm_text(b.descricao)
                # 1) Repetição literal de linha (ex.: quebra de página em PDF)
                if a.item_numero and a.item_numero == b.item_numero and norm_a == norm_b:
                    flagged_pairs.add((id(a), id(b)))
                    add_finding(
                        regra_codigo="DET-03",
                        titulo="Linha repetida na tabela (duplicidade exata / quebra de página)",
                        descricao=(
                            f"O item nº {a.item_numero} ('{a.descricao}', R$ {tot_a:,.2f}) aparece repetido em "
                            f"{_item_location(a)} e {_item_location(b)}, inflando a soma da proposta."
                        ),
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="alta",
                        item_id=a.item_numero,
                        aba_celula=f"{_item_location(a)} & {_item_location(b)}",
                        evidencia_literal=f"Item {a.item_numero} duplicado ('{a.descricao[:45]}', R$ {tot_a:.2f})",
                        estimativa_risco_brl=tot_a,
                        pergunta_negociacao="Confirmar se a linha repetida na quebra de página está sendo somada duas vezes no valor global.",
                    )
                    continue

                if a.codigo and b.codigo:
                    continue

                # Itens em grupos/blocos distintos (ex.: Grupo 3 vs Grupo 6) podem repetir legitimamente (caçambas, transporte, limpeza)
                if a.grupo_origem and b.grupo_origem and _norm_text(a.grupo_origem) != _norm_text(b.grupo_origem):
                    continue
                if a.item_numero and b.item_numero and "." in a.item_numero and "." in b.item_numero:
                    if a.item_numero.split(".", 1)[0].strip() != b.item_numero.split(".", 1)[0].strip():
                        continue

                sim = _jaccard(toks_a, _tokens(b.descricao))
                # 2) Duplicidade exata ou quase idêntica sem código
                if sim >= 0.85:
                    flagged_pairs.add((id(a), id(b)))
                    add_finding(
                        regra_codigo="DET-03",
                        titulo="Item duplicado na planilha orçamentária (sem código de referência)",
                        descricao=(
                            f"O serviço '{a.descricao}' (qtd {a.quantidade:g} {unit_a}, R$ {tot_a:,.2f}) aparece "
                            f"repetido em {_item_location(a)} e {_item_location(b)} com o mesmo valor."
                        ),
                        grau_certeza="GC3_DISTORCAO_COMERCIAL",
                        severidade="alta",
                        item_id=f"{a.item_numero or '?'} / {b.item_numero or '?'}",
                        aba_celula=f"{_item_location(a)} & {_item_location(b)}",
                        evidencia_literal=f"Duplicidade sem código: '{a.descricao[:45]}' ({a.quantidade:g} {unit_a}, R$ {tot_a:.2f})",
                        estimativa_risco_brl=min(tot_a, tot_b),
                        pergunta_negociacao=f"O serviço '{a.descricao}' foi cobrado em duplicidade ou refere-se a locais/frentes distintos?",
                    )
                # 3) Descrições diferentes mas equivalentes com mesma unidade, quantidade > 1 e valor exato
                elif sim >= 0.30 and unit_a != "VB" and (a.quantidade or 0) > 1.0 and tot_a >= 500.0:
                    flagged_pairs.add((id(a), id(b)))
                    add_finding(
                        regra_codigo="DET-03",
                        titulo="Possível duplicidade com descrições equivalentes (mesma quantidade e valor exato)",
                        descricao=(
                            f"Os itens '{a.descricao}' e '{b.descricao}' possuem exatamente a mesma unidade ({unit_a}), "
                            f"quantidade ({a.quantidade:g}) e valor total (R$ {tot_a:,.2f}), indicando possível cobrança em duplicidade com redação alterada."
                        ),
                        grau_certeza="GC3_DISTORCAO_COMERCIAL",
                        severidade="alta",
                        item_id=f"{a.item_numero or '?'} / {b.item_numero or '?'}",
                        aba_celula=f"{_item_location(a)} & {_item_location(b)}",
                        evidencia_literal=f"'{a.descricao[:35]}' vs '{b.descricao[:35]}' | {a.quantidade:g} {unit_a} | R$ {tot_a:.2f}",
                        estimativa_risco_brl=min(tot_a, tot_b),
                        pergunta_negociacao="Confirmar se estes dois itens com mesma quantidade e valor exato correspondem a serviços distintos ou duplicados.",
                    )

        # Divergência de preço unitário implícito (Total / Qtd) para o mesmo serviço
        by_desc_unit: dict[tuple[str, str], list[tuple[NormalizedBudgetItem, float]]] = defaultdict(list)
        for item in items:
            u = _norm_unit(item.unidade)
            tot = _item_effective_total(item)
            if not u or u == "VB" or not item.quantidade or item.quantidade <= 0 or tot <= 0:
                continue
            pu = item.preco_unitario_sem_bdi or (tot / item.quantidade)
            by_desc_unit[(_norm_text(item.descricao), u)].append((item, pu))

        for (_, u), group in by_desc_unit.items():
            if len(group) < 2:
                continue
            group_sorted = sorted(group, key=lambda pair: pair[1])
            min_item, min_pu = group_sorted[0]
            max_item, max_pu = group_sorted[-1]
            risk = (max_pu - min_pu) * (max_item.quantidade or 1.0)
            if min_pu > 0 and (max_pu / min_pu) >= 1.20 and risk >= 500.0:
                add_finding(
                    regra_codigo="DET-03",
                    titulo="Preços unitários divergentes para o mesmo serviço na planilha",
                    descricao=(
                        f"O serviço '{max_item.descricao}' apresenta preço unitário de R$ {max_pu:.2f}/{u} "
                        f"({_item_location(max_item)}) frente a R$ {min_pu:.2f}/{u} ({_item_location(min_item)}) — "
                        f"variação de +{((max_pu / min_pu) - 1) * 100:.1f}% para o mesmo item."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade="alta",
                    item_id=f"{max_item.item_numero or '?'} vs {min_item.item_numero or '?'}",
                    aba_celula=f"{_item_location(max_item)} & {_item_location(min_item)}",
                    evidencia_literal=f"PU R$ {max_pu:.2f}/{u} vs R$ {min_pu:.2f}/{u} (+{((max_pu / min_pu) - 1) * 100:.1f}%)",
                    estimativa_risco_brl=risk,
                    pergunta_negociacao="Por que o mesmo serviço está precificado com valores unitários tão diferentes dentro da mesma proposta?",
                )

    # ------------------------------------------------------------------
    # DET-04: Erros de tipagem / auto-formatação de data no Excel
    # ------------------------------------------------------------------
    def _check_det04_excel_date_anomalies(self, wb: NormalizedWorkbook, add_finding) -> None:
        for sheet in wb.abas:
            for anomaly in sheet.celulas_com_data_suspeita:
                add_finding(
                    regra_codigo="DET-04",
                    titulo="Possível especificação técnica convertida em data pelo Excel",
                    descricao=(
                        f"A célula {anomaly.aba}!{anomaly.celula} contém uma data ({anomaly.valor_iso}) "
                        f"em contexto técnico ('{anomaly.contexto_linha}'), padrão típico de fração/bitola (ex.: '3/4') auto-formatada."
                    ),
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    aba_celula=f"{anomaly.aba}!{anomaly.celula}",
                    evidencia_literal=f"Data '{anomaly.valor_iso}' em '{anomaly.contexto_linha}'",
                    pergunta_negociacao=f"Confirmar a especificação/bitola correta da célula {anomaly.aba}!{anomaly.celula}, que foi convertida em data pelo Excel.",
                )

    # ------------------------------------------------------------------
    # DET-05: Vínculo memória de cálculo x planilha e erros de fórmula
    # ------------------------------------------------------------------
    def _check_det05_memory_links_and_formula_errors(self, wb: NormalizedWorkbook, add_finding) -> None:
        for sheet in wb.abas:
            errors_by_code: dict[str, list[str]] = defaultdict(list)
            for row in sheet.linhas:
                for col_idx, val in enumerate(row.valores):
                    if isinstance(val, str) and val.strip().upper() in _EXCEL_ERRORS:
                        err_code = val.strip().upper()
                        errors_by_code[err_code].append(f"L{row.linha_excel}C{col_idx + 1}")

            for err_code, coords in errors_by_code.items():
                amostra = ", ".join(coords[:5]) + ("..." if len(coords) > 5 else "")
                if len(coords) == 1:
                    titulo = f"Erro de fórmula Excel ({err_code}) detectado"
                    desc = f"A aba '{sheet.nome}' ({coords[0]}) contém o erro de fórmula '{err_code}'."
                else:
                    titulo = f"{len(coords)} erros de fórmula Excel ({err_code}) na aba '{sheet.nome}'"
                    desc = (
                        f"A aba '{sheet.nome}' apresenta {len(coords)} células com erro '{err_code}' "
                        f"(ex.: {amostra}), indicando fórmulas quebradas ou referências inválidas."
                    )
                add_finding(
                    regra_codigo="DET-05",
                    titulo=titulo,
                    descricao=desc,
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="critica",
                    aba_celula=f"{sheet.nome}!{coords[0]}",
                    evidencia_literal=f"{len(coords)} ocorrência(s) de '{err_code}' em '{sheet.nome}' ({amostra})",
                    pergunta_negociacao=f"Corrigir as referências quebradas ({err_code}) na aba '{sheet.nome}' ({amostra}).",
                )

        if wb.tipo_arquivo == "xlsx" and len(wb.itens) >= 3:
            cross_sheet_qty = [
                i for i in wb.itens if "quantidade" in i.formulas and "!" in i.formulas["quantidade"]
            ]
            if len(cross_sheet_qty) >= 2 and len(cross_sheet_qty) < len(wb.itens):
                for item in wb.itens:
                    if item.quantidade is not None and "quantidade" not in item.formulas:
                        add_finding(
                            regra_codigo="DET-05",
                            titulo="Quantitativo desacoplado da memória de cálculo",
                            descricao=(
                                f"Item '{item.descricao}' possui quantidade digitada manualmente ({item.quantidade}), "
                                f"enquanto outros itens da mesma aba puxam o quantitativo por fórmula de abas auxiliares."
                            ),
                            grau_certeza="GC1_ERRO_COMPROVADO",
                            severidade="media",
                            item_id=item.item_numero or item.codigo,
                            aba_celula=_item_location(item),
                            evidencia_literal=f"Quantidade={item.quantidade} sem vínculo de fórmula (outros itens usam referência inter-abas)",
                            pergunta_negociacao="Qual a origem/memória de cálculo do quantitativo digitado manualmente neste item?",
                        )

    # ------------------------------------------------------------------
    # DET-06: Balanço elétrico aritmético (NBR 5410 / NR-10)
    # ------------------------------------------------------------------
    def _check_det06_electrical_balance(self, wb: NormalizedWorkbook, add_finding) -> None:
        qdc_capacity = 0
        qdc_is_din = False
        qdc_items: list[NormalizedBudgetItem] = []
        total_modules = 0
        has_breakers = False
        has_dr = False
        has_dps = False
        nema_items: list[NormalizedBudgetItem] = []

        cap_re = re.compile(r"(\d+)\s*(?:disjuntor(?:es)?|modulo(?:s)?|circuito(?:s)?|polo(?:s)?)", re.IGNORECASE)

        for item in wb.itens:
            desc = _norm_text(item.descricao)
            qtd = int(round(item.quantidade)) if item.quantidade and item.quantidade > 0 else 1

            if "quadro de distribuicao" in desc or re.search(r"\bqdc\b", desc):
                qdc_items.append(item)
                if "din" in desc:
                    qdc_is_din = True
                m = cap_re.search(desc)
                if m:
                    qdc_capacity += int(m.group(1)) * qtd
            elif "disjuntor" in desc:
                has_breakers = True
                if "nema" in desc:
                    nema_items.append(item)
                if "tetrapolar" in desc:
                    total_modules += 4 * qtd
                elif "tripolar" in desc:
                    total_modules += 3 * qtd
                elif "bipolar" in desc:
                    total_modules += 2 * qtd
                else:
                    total_modules += 1 * qtd

            if re.search(r"\b(?:idr|dr)\b", desc) or "diferencial residual" in desc:
                has_dr = True
                polos = 4 if "tetrapolar" in desc else 2
                total_modules += polos * qtd

            if re.search(r"\bdps\b", desc) or "protetor de surto" in desc or "dispositivo de protecao contra surto" in desc:
                has_dps = True
                total_modules += 1 * qtd

        if qdc_capacity > 0 and total_modules > qdc_capacity:
            ref_qdc = qdc_items[0]
            add_finding(
                regra_codigo="DET-06",
                titulo="Sobrecarga física do Quadro de Distribuição (QDC)",
                descricao=(
                    f"Os dispositivos lançados (disjuntores, DR e DPS) somam {total_modules} módulos DIN, "
                    f"excedendo a capacidade nominal do QDC especificado ({qdc_capacity} módulos)."
                ),
                grau_certeza="GC1_ERRO_COMPROVADO",
                severidade="critica",
                item_id=ref_qdc.item_numero or ref_qdc.codigo,
                aba_celula=_item_location(ref_qdc),
                evidencia_literal=f"Módulos lançados={total_modules} > Capacidade QDC={qdc_capacity}",
                pergunta_negociacao=f"O QDC especificado ({qdc_capacity} módulos) não comporta os {total_modules} módulos lançados. Qual quadro com reserva técnica (NBR 5410) será fornecido?",
            )
        elif qdc_capacity > 0 and total_modules > 0:
            reserva_pct = ((qdc_capacity - total_modules) / qdc_capacity) * 100.0
            min_res = self.base_logica.parametros_gerais.eletrica_nbr5410.reserva_minima_qdc_pct
            if reserva_pct < min_res:
                ref_qdc = qdc_items[0]
                add_finding(
                    regra_codigo="DET-06",
                    titulo="Reserva técnica insuficiente no Quadro de Distribuição (QDC)",
                    descricao=(
                        f"O QDC de {qdc_capacity} módulos com {total_modules} módulos ocupados deixa apenas "
                        f"{reserva_pct:.1f}% de reserva (abaixo do parâmetro mínimo de {min_res:.0f}%)."
                    ),
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="media",
                    item_id=ref_qdc.item_numero or ref_qdc.codigo,
                    aba_celula=_item_location(ref_qdc),
                    evidencia_literal=f"Reserva QDC={reserva_pct:.1f}% < {min_res:.0f}% ({total_modules}/{qdc_capacity})",
                    pergunta_negociacao="O quadro de distribuição prevê espaço de reserva técnica conforme NBR 5410?",
                )

        if qdc_is_din and nema_items:
            for item in nema_items:
                add_finding(
                    regra_codigo="DET-06",
                    titulo="Incompatibilidade de padrão elétrico (Disjuntor NEMA em QDC DIN)",
                    descricao=f"Item '{item.descricao}' especifica disjuntor padrão NEMA em orçamento com quadro padrão DIN.",
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=_item_location(item),
                    evidencia_literal=f"Disjuntor NEMA ('{item.descricao}') vs QDC padrão DIN",
                    pergunta_negociacao="Os disjuntores serão unificados no padrão DIN compatível com o quadro especificado?",
                )

        if (qdc_items or has_breakers) and not has_dr:
            add_finding(
                regra_codigo="DET-06",
                titulo="Ausência de dispositivo DR (<= 30 mA) nas instalações elétricas",
                descricao="Foram detectados quadros/disjuntores sem previsão de Interruptor Diferencial Residual (DR/IDR <= 30 mA), obrigatório pela NBR 5410 em áreas molhadas/externas.",
                grau_certeza="GC2_OMISSAO_PROVAVEL",
                severidade="critica",
                evidencia_literal="Disjuntores/QDC presentes sem nenhum item contendo DR / IDR / Diferencial Residual",
                pergunta_negociacao="O dispositivo DR (<= 30 mA) para proteção contra choques em áreas molhadas está incluso no fornecimento do quadro?",
            )

        if (qdc_items or has_breakers) and not has_dps:
            add_finding(
                regra_codigo="DET-06",
                titulo="Ausência de dispositivo DPS (proteção contra surtos)",
                descricao="Foram detectados quadros/disjuntores sem previsão de Dispositivo de Proteção contra Surtos (DPS), exigido pela NBR 5410.",
                grau_certeza="GC2_OMISSAO_PROVAVEL",
                severidade="alta",
                evidencia_literal="Disjuntores/QDC presentes sem nenhum item contendo DPS / Protetor de Surto",
                pergunta_negociacao="Os dispositivos DPS exigidos pela NBR 5410 estão inclusos no quadro de distribuição?",
            )

    # ------------------------------------------------------------------
    # DET-07: Exclusões literais SINAPI (Regex)
    # ------------------------------------------------------------------
    def _check_det07_literal_sinapi_exclusions(
        self,
        wb: NormalizedWorkbook,
        sinapi_cache: dict[str, SinapiItem | None],
        add_finding,
    ) -> None:
        compiled = [re.compile(pat, re.IGNORECASE) for pat in self.base_logica.parametros_gerais.regex_exclusoes_sinapi]
        all_descs_clean = [_norm_text(i.descricao) for i in wb.itens]

        for idx, item in enumerate(wb.itens):
            sinapi = sinapi_cache.get(item.codigo) if item.codigo else None
            texts_to_scan = [item.descricao]
            if sinapi and sinapi.descricao and _norm_text(sinapi.descricao) != _norm_text(item.descricao):
                texts_to_scan.append(sinapi.descricao)

            matched_clause: str | None = None
            for txt in texts_to_scan:
                for rx in compiled:
                    m = rx.search(txt)
                    if m:
                        start = max(0, m.start() - 10)
                        end = min(len(txt), m.end() + 45)
                        matched_clause = txt[start:end].strip()
                        break
                if matched_clause:
                    break

            if not matched_clause:
                continue

            clause_norm = _norm_text(matched_clause)
            compensated = False
            detected_target: str | None = None

            for target_key, synonyms in _EXCLUSION_TARGET_TERMS.items():
                if any(s in clause_norm for s in synonyms):
                    detected_target = target_key
                    for other_idx, other_desc in enumerate(all_descs_clean):
                        if other_idx == idx:
                            continue
                        if any(s in other_desc for s in synonyms) and not any(rx.search(other_desc) for rx in compiled):
                            compensated = True
                            break
                    break

            if not compensated:
                add_finding(
                    regra_codigo="DET-07",
                    titulo="Exclusão literal em composição sem item compensatório",
                    descricao=(
                        f"O item '{item.descricao}' contém exclusão contratual literal ('{matched_clause}') "
                        f"sem item compensatório identificado no restante da planilha."
                    ),
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=_item_location(item),
                    evidencia_literal=f"Cláusula literal: '{matched_clause}'" + (f" (alvo: {detected_target})" if detected_target else ""),
                    pergunta_negociacao=f"A descrição do item exclui explicitamente '{matched_clause}'. Esse fornecimento/serviço será cobrado como aditivo?",
                )

    # ------------------------------------------------------------------
    # DET-08: Auditoria de BDI global, item a item e encargos/regime
    # ------------------------------------------------------------------
    def _check_det08_bdi_and_tax_regime(self, wb: NormalizedWorkbook, add_finding) -> float | None:
        bdi_cfg = self.base_logica.parametros_gerais.bdi
        bdi_decl = wb.bdi_declarado_pct

        if bdi_decl is not None:
            if bdi_decl < bdi_cfg.faixa_residencial_min_pct or bdi_decl > bdi_cfg.faixa_residencial_max_pct:
                sev: Severity = "alta" if (bdi_decl > 35.0 or bdi_decl < 10.0) else "media"
                add_finding(
                    regra_codigo="DET-08",
                    titulo="BDI declarado fora da faixa referencial residencial",
                    descricao=(
                        f"O BDI declarado ({bdi_decl:.2f}%) está fora da faixa referencial de engenharia "
                        f"para obras residenciais ({bdi_cfg.faixa_residencial_min_pct:.0f}% a {bdi_cfg.faixa_residencial_max_pct:.0f}% — Acórdão TCU 2622/2013)."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade=sev,
                    evidencia_literal=f"BDI declarado={bdi_decl:.2f}% (referência: {bdi_cfg.faixa_residencial_min_pct:.0f}%–{bdi_cfg.faixa_residencial_max_pct:.0f}%)",
                    pergunta_negociacao="Qual a composição analítica (impostos, administração central, riscos e lucro) que justifica o BDI aplicado?",
                )
        elif (
            wb.triagem is not None
            and wb.triagem.modo == "MODO_B_SIMPLIFICADO"
            and not wb.triagem.possui_precos_unitarios
            and len(wb.itens) >= 3
        ):
            add_finding(
                regra_codigo="DET-08",
                titulo="Proposta simplificada sem preços unitários, BDI declarado ou códigos de referência (SINAPI)",
                descricao=(
                    f"A proposta apresenta {len(wb.itens)} itens apenas com valores totais fechados, omitindo "
                    f"preços unitários, percentual de BDI e códigos de composição de referência, o que impede "
                    f"auditoria direta de custos diretos x indiretos e facilita aditivos."
                ),
                grau_certeza="GC3_DISTORCAO_COMERCIAL",
                severidade="alta",
                evidencia_literal="Modo B Simplificado: sem coluna de PU, sem BDI declarado e sem base SINAPI",
                pergunta_negociacao="Solicitar planilha analítica aberta com preços unitários, composição de BDI e encargos sociais antes da assinatura.",
            )

        # BDI efetivo por item e global
        sum_sem = 0.0
        sum_com = 0.0
        for item in wb.itens:
            eff_bdi: float | None = None
            base_val: float | None = None
            if item.preco_unitario_sem_bdi and item.preco_unitario_sem_bdi > 0 and item.preco_unitario_com_bdi is not None:
                eff_bdi = ((item.preco_unitario_com_bdi / item.preco_unitario_sem_bdi) - 1.0) * 100.0
                base_val = item.preco_unitario_sem_bdi * (item.quantidade or 1.0)
                sum_sem += base_val
                sum_com += item.preco_unitario_com_bdi * (item.quantidade or 1.0)
            elif item.total_sem_bdi and item.total_sem_bdi > 0 and item.total_com_bdi is not None:
                eff_bdi = ((item.total_com_bdi / item.total_sem_bdi) - 1.0) * 100.0
                base_val = item.total_sem_bdi
                sum_sem += item.total_sem_bdi
                sum_com += item.total_com_bdi

            if eff_bdi is not None and bdi_decl is not None:
                diff_pp = abs(eff_bdi - bdi_decl)
                if diff_pp > bdi_cfg.tolerancia_divergencia_item_pp:
                    risk = abs(eff_bdi - bdi_decl) / 100.0 * (base_val or 0.0)
                    add_finding(
                        regra_codigo="DET-08",
                        titulo="Divergência entre BDI efetivo do item e BDI declarado",
                        descricao=(
                            f"Item '{item.descricao}' aplica BDI efetivo de {eff_bdi:.2f}%, divergindo "
                            f"{diff_pp:.2f} p.p. do BDI declarado ({bdi_decl:.2f}%)."
                        ),
                        grau_certeza="GC3_DISTORCAO_COMERCIAL",
                        severidade="alta",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"BDI efetivo={eff_bdi:.2f}% vs BDI declarado={bdi_decl:.2f}% (desvio={diff_pp:.2f} p.p.)",
                        estimativa_risco_brl=risk,
                        pergunta_negociacao="Por que este item aplica BDI diferente do percentual declarado no cabeçalho da proposta?",
                    )

        bdi_efetivo_global: float | None = None
        if sum_sem > 0 and sum_com > 0:
            bdi_efetivo_global = round(((sum_com / sum_sem) - 1.0) * 100.0, 2)
            if bdi_decl is not None and abs(bdi_efetivo_global - bdi_decl) > bdi_cfg.tolerancia_divergencia_item_pp:
                add_finding(
                    regra_codigo="DET-08",
                    titulo="Divergência entre BDI efetivo global e BDI declarado",
                    descricao=(
                        f"O BDI efetivo global recalculado ({bdi_efetivo_global:.2f}%) diverge do BDI declarado "
                        f"({bdi_decl:.2f}%) acima da tolerância de {bdi_cfg.tolerancia_divergencia_item_pp:.1f} p.p."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade="alta",
                    evidencia_literal=f"BDI global efetivo={bdi_efetivo_global:.2f}% vs declarado={bdi_decl:.2f}%",
                    estimativa_risco_brl=abs(sum_com - sum_sem * (1.0 + bdi_decl / 100.0)),
                    pergunta_negociacao="Alinhar o BDI efetivamente aplicado na planilha ao percentual declarado no resumo.",
                )

        # Auditoria de coluna explícita 'BDI (%)' por item (padrão Sienge/Volare/empreiteiros)
        explicit_bdis = [(item, round(item.bdi_item_pct, 2)) for item in wb.itens if item.bdi_item_pct is not None and item.bdi_item_pct > 0]
        if len(explicit_bdis) >= 3:
            bdi_counts = Counter(b for _, b in explicit_bdis)
            modal_bdi, _ = bdi_counts.most_common(1)[0]
            if bdi_efetivo_global is None:
                bdi_efetivo_global = modal_bdi

            if bdi_decl is not None and abs(modal_bdi - bdi_decl) > bdi_cfg.tolerancia_divergencia_item_pp:
                add_finding(
                    regra_codigo="DET-08",
                    titulo="Divergência entre BDI declarado na capa/resumo e BDI aplicado na planilha",
                    descricao=(
                        f"A capa/resumo declara BDI de {bdi_decl:.2f}%, mas a coluna BDI da planilha aplica "
                        f"predominantemente {modal_bdi:.2f}% (diferença de {abs(modal_bdi - bdi_decl):.2f} p.p.)."
                    ),
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    evidencia_literal=f"BDI capa/declarado={bdi_decl:.2f}% vs BDI modal planilha={modal_bdi:.2f}%",
                    pergunta_negociacao="Esclarecer qual é o BDI contratual válido (o da capa ou o aplicado na coluna BDI da planilha).",
                )
            elif bdi_decl is None and (modal_bdi < bdi_cfg.faixa_residencial_min_pct or modal_bdi > bdi_cfg.faixa_residencial_max_pct):
                add_finding(
                    regra_codigo="DET-08",
                    titulo="BDI aplicado na planilha fora da faixa referencial residencial",
                    descricao=(
                        f"A coluna BDI da planilha aplica predominantemente {modal_bdi:.2f}%, fora da faixa "
                        f"referencial residencial ({bdi_cfg.faixa_residencial_min_pct:.0f}% a {bdi_cfg.faixa_residencial_max_pct:.0f}% — Acórdão TCU 2622/2013)."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade="alta" if modal_bdi > 35.0 else "media",
                    evidencia_literal=f"BDI modal planilha={modal_bdi:.2f}%",
                    pergunta_negociacao="Apresentar composição analítica do BDI aplicado na planilha.",
                )

            for item, item_bdi in explicit_bdis:
                diff_pp = abs(item_bdi - modal_bdi)
                if diff_pp > bdi_cfg.tolerancia_divergencia_item_pp:
                    tot = _item_effective_total(item)
                    custo_base = tot / (1.0 + item_bdi / 100.0) if tot > 0 else 0.0
                    risk = abs(tot - custo_base * (1.0 + modal_bdi / 100.0)) if tot > 0 else None
                    add_finding(
                        regra_codigo="DET-08",
                        titulo="BDI divergente/inflado em item específico frente ao padrão da planilha",
                        descricao=(
                            f"Item '{item.descricao}' aplica BDI de {item_bdi:.2f}% frente ao BDI padrão de "
                            f"{modal_bdi:.2f}% nos demais itens (desvio de {diff_pp:.2f} p.p.)."
                        ),
                        grau_certeza="GC1_ERRO_COMPROVADO",
                        severidade="alta",
                        item_id=item.item_numero or item.codigo,
                        aba_celula=_item_location(item),
                        evidencia_literal=f"BDI item={item_bdi:.2f}% vs BDI padrão planilha={modal_bdi:.2f}%",
                        estimativa_risco_brl=risk,
                        pergunta_negociacao=f"Por que o item '{item.descricao}' aplica BDI de {item_bdi:.2f}% enquanto os demais itens usam {modal_bdi:.2f}%?",
                    )

        # Contradição Desonerado x Não Desonerado no texto/abas
        all_text_chunks: list[str] = [s.conteudo for s in wb.secoes_texto]
        for sheet in wb.abas:
            for row in sheet.linhas[:50]:
                all_text_chunks.append(" ".join(str(v) for v in row.valores if v is not None))
        full_norm = _norm_text(" ".join(all_text_chunks))

        has_desonerado = bool(re.search(r"\b(?:com desoneracao|desonerado|cprb)\b", full_norm))
        has_nao_desonerado = bool(re.search(r"\b(?:sem desoneracao|nao desonerado)\b", full_norm))
        if has_desonerado and has_nao_desonerado:
            add_finding(
                regra_codigo="DET-08",
                titulo="Contradição de regime tributário (Desonerado × Não Desonerado)",
                descricao=(
                    "Foram encontradas referências simultâneas a regime Desonerado/CPRB e Não Desonerado "
                    "no mesmo pacote orçamentário, com risco de bitributação ou encargos inconsistentes."
                ),
                grau_certeza="GC3_DISTORCAO_COMERCIAL",
                severidade="critica",
                evidencia_literal="Coocorrência textual de 'Desonerado/CPRB' e 'Não Desonerado / Sem Desoneração'",
                pergunta_negociacao="O orçamento foi elaborado sob regime Desonerado (com CPRB no BDI) ou Não Desonerado (INSS patronal nos encargos)?",
            )

        return bdi_efetivo_global

    # ------------------------------------------------------------------
    # DET-09: Reconstrução da Curva ABC (Pareto 80/15/5)
    # ------------------------------------------------------------------
    def _check_det09_curva_abc(self, wb: NormalizedWorkbook, add_finding) -> CurvaABCResult:
        abc_cfg = self.base_logica.parametros_gerais.curva_abc
        scored = [(_item_effective_total(i), i) for i in wb.itens if _item_effective_total(i) > 0]
        scored.sort(key=lambda pair: pair[0], reverse=True)
        total_geral = round(sum(v for v, _ in scored), 2)

        abc_items: list[CurvaABCItem] = []
        acumulado = 0.0
        faixa_counts = {"A": 0, "B": 0, "C": 0}

        for idx, (val, item) in enumerate(scored, start=1):
            part = (val / total_geral) * 100.0 if total_geral > 0 else 0.0
            prev_acum = acumulado
            acumulado = min(100.0, acumulado + part)
            if prev_acum < abc_cfg.faixa_a_limite_pct:
                faixa = "A"
            elif prev_acum < abc_cfg.faixa_b_limite_pct:
                faixa = "B"
            else:
                faixa = "C"
            faixa_counts[faixa] += 1
            abc_items.append(
                CurvaABCItem(
                    ordem=idx,
                    item_numero=item.item_numero,
                    codigo=item.codigo,
                    descricao=item.descricao,
                    valor_total=round(val, 2),
                    participacao_pct=round(part, 2),
                    acumulado_pct=round(acumulado, 2),
                    faixa=faixa,
                )
            )

        # Verifica se existe aba CURVA ABC estática (sem fórmulas)
        if wb.tipo_arquivo == "xlsx":
            for sheet in wb.abas:
                if "curva abc" in _norm_text(sheet.nome) and len(sheet.linhas) >= 3:
                    any_formula = any(bool(r.formulas) for r in sheet.linhas)
                    if not any_formula:
                        add_finding(
                            regra_codigo="DET-09",
                            titulo="Aba Curva ABC colada estaticamente (sem fórmulas)",
                            descricao=(
                                f"A aba '{sheet.nome}' não possui fórmulas vinculadas ao orçamento, "
                                f"podendo apresentar classificação Pareto desatualizada frente ao recálculo real."
                            ),
                            grau_certeza="GC3_DISTORCAO_COMERCIAL",
                            severidade="media",
                            aba_celula=sheet.nome,
                            evidencia_literal=f"Aba '{sheet.nome}' com {sheet.linhas_uteis} linhas úteis e 0 fórmulas",
                            pergunta_negociacao="A Curva ABC foi gerada automaticamente a partir da versão final da planilha orçamentária?",
                        )

        return CurvaABCResult(
            total_geral=total_geral,
            qtd_faixa_a=faixa_counts["A"],
            qtd_faixa_b=faixa_counts["B"],
            qtd_faixa_c=faixa_counts["C"],
            itens=abc_items,
        )

    # ------------------------------------------------------------------
    # DET-10: Integridade estrutural (composições zeradas e grupos fantasma)
    # ------------------------------------------------------------------
    def _check_det10_structural_integrity(self, wb: NormalizedWorkbook, add_finding) -> None:
        for item in wb.itens:
            pu = item.preco_unitario_com_bdi if item.preco_unitario_com_bdi is not None else item.preco_unitario_sem_bdi
            tot = item.total_com_bdi if item.total_com_bdi is not None else item.total_sem_bdi
            if (pu is not None and pu == 0.0) or (tot is not None and tot == 0.0):
                add_finding(
                    regra_codigo="DET-10",
                    titulo="Item ou composição zerada (R$ 0,00)",
                    descricao=(
                        f"O item '{item.descricao}' (código {item.codigo or 'sem código'}) está com preço unitário ou total zerado (R$ 0,00)."
                    ),
                    grau_certeza="GC3_DISTORCAO_COMERCIAL",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=_item_location(item),
                    evidencia_literal=f"PU={pu} | Total={tot} em '{item.descricao}'",
                    pergunta_negociacao="Por que este item está zerado (R$ 0,00)? Ele será executado sem custo ou foi esquecido na precificação?",
                )

        # Detecção de "grupos fantasma" na aba principal (grupo com valor > 0 e 0 subitens)
        if wb.aba_orcamento_principal:
            main_sheet = next((s for s in wb.abas if s.nome == wb.aba_orcamento_principal), None)
            if main_sheet is not None:
                best_idx = -1
                best_score = 0
                best_map: dict[str, int] = {}
                for idx, row in enumerate(main_sheet.linhas[:40]):
                    cmap = _detect_column_map(row.valores)
                    sc = _header_score(cmap)
                    if sc > best_score:
                        best_score = sc
                        best_idx = idx
                        best_map = cmap

                if best_idx >= 0 and "descricao" in best_map:
                    desc_c = best_map["descricao"]
                    num_c = best_map.get("item_numero")
                    und_c = best_map.get("unidade")
                    qtd_c = best_map.get("quantidade")
                    tot_c = best_map.get("total_com_bdi", best_map.get("total_sem_bdi"))
                    pending_group: tuple[int, str, str, float] | None = None
                    subitem_count = 0
                    subitem_sum = 0.0

                    def _flush_group(next_group_num: str = "") -> None:
                        nonlocal pending_group, subitem_count, subitem_sum
                        if pending_group is None:
                            return
                        grp_line, grp_num, grp_desc, grp_tot = pending_group
                        is_parent_of_next = bool(
                            grp_num and next_group_num and next_group_num.startswith(f"{grp_num}.")
                        )
                        if subitem_count == 0 and grp_tot > 0 and not is_parent_of_next:
                            add_finding(
                                regra_codigo="DET-10",
                                titulo="Grupo fantasma com valor total mas sem subitens",
                                descricao=(
                                    f"O grupo '{grp_desc}' na aba '{main_sheet.nome}' (linha {grp_line}) "
                                    f"apresenta total de R$ {grp_tot:.2f} sem nenhum serviço/subitem discriminado abaixo dele."
                                ),
                                grau_certeza="GC3_DISTORCAO_COMERCIAL",
                                severidade="alta",
                                item_id=grp_num or None,
                                aba_celula=f"{main_sheet.nome}!L{grp_line}",
                                evidencia_literal=f"Grupo '{grp_desc}' = R$ {grp_tot:.2f} com 0 subitens",
                                estimativa_risco_brl=grp_tot,
                                pergunta_negociacao=f"Quais serviços compõem o valor de R$ {grp_tot:.2f} lançado no grupo '{grp_desc}' sem itens discriminados?",
                            )
                        elif subitem_count > 0 and grp_tot > 0:
                            diff = abs(grp_tot - subitem_sum)
                            tol = max(1.0, 0.005 * abs(grp_tot))
                            if diff > tol:
                                add_finding(
                                    regra_codigo="DET-01",
                                    titulo="Divergência aritmética no subtotal do grupo",
                                    descricao=(
                                        f"O subtotal do grupo '{grp_desc}' ({grp_num or f'L{grp_line}'}) informa "
                                        f"R$ {grp_tot:.2f}, mas a soma dos seus {subitem_count} subitens resulta em "
                                        f"R$ {subitem_sum:.2f} (diferença de R$ {diff:.2f})."
                                    ),
                                    grau_certeza="GC1_ERRO_COMPROVADO",
                                    severidade="critica",
                                    item_id=grp_num or None,
                                    aba_celula=f"{main_sheet.nome}!L{grp_line}",
                                    evidencia_literal=f"Subtotal '{grp_desc}'={grp_tot:.2f} vs Soma subitens={subitem_sum:.2f} (diff={diff:.2f})",
                                    estimativa_risco_brl=diff,
                                    pergunta_negociacao=f"Corrigir a fórmula de subtotal do grupo '{grp_desc}', que diverge R$ {diff:.2f} da soma dos itens.",
                                )

                    for row in main_sheet.linhas[best_idx + 1 :]:
                        vals = row.valores
                        desc = str(vals[desc_c]).strip() if desc_c < len(vals) and vals[desc_c] is not None else ""
                        if not desc or _is_total_label(desc):
                            continue
                        num_str = str(vals[num_c]).strip() if num_c is not None and num_c < len(vals) and vals[num_c] is not None else ""
                        und = str(vals[und_c]).strip() if und_c is not None and und_c < len(vals) and vals[und_c] is not None else ""
                        qtd = _parse_number(vals[qtd_c]) if qtd_c is not None and qtd_c < len(vals) else None
                        tot = _parse_number(vals[tot_c]) if tot_c is not None and tot_c < len(vals) else None

                        if not und and qtd is None:
                            _flush_group(next_group_num=num_str)
                            pending_group = (row.linha_excel, num_str, desc, tot or 0.0)
                            subitem_count = 0
                            subitem_sum = 0.0
                        else:
                            subitem_count += 1
                            if tot is not None:
                                subitem_sum += tot

                    _flush_group()

        # Verificação documental genérica: múltiplos CNPJs divergentes no mesmo orçamento
        cnpj_re = re.compile(r"\b\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}\b")
        found_cnpjs: dict[str, set[str]] = defaultdict(set)
        for sheet in wb.abas:
            for row in sheet.linhas[:40]:
                for val in row.valores:
                    if val is None:
                        continue
                    for match in cnpj_re.findall(str(val)):
                        found_cnpjs[match].add(sheet.nome)
        for sec in wb.secoes_texto[:15]:
            for match in cnpj_re.findall(sec.conteudo):
                found_cnpjs[match].add(sec.titulo)
        if len(found_cnpjs) >= 2:
            detalhes = "; ".join(f"{cnpj} ({', '.join(sorted(origens))})" for cnpj, origens in sorted(found_cnpjs.items()))
            add_finding(
                regra_codigo="DET-10",
                titulo="Divergência documental: múltiplos CNPJs no mesmo pacote orçamentário",
                descricao=(
                    f"Foram identificados {len(found_cnpjs)} CNPJs distintos entre as abas/documentos da proposta: {detalhes}."
                ),
                grau_certeza="GC3_DISTORCAO_COMERCIAL",
                severidade="media",
                evidencia_literal=f"CNPJs divergentes: {detalhes}",
                pergunta_negociacao="Qual é o CNPJ oficial da empresa contratada que emitirá o contrato e as notas fiscais da obra?",
            )


def audit_deterministic(
    workbook: NormalizedWorkbook,
    *,
    uf: str = "PR",
    regime: SinapiRegime = "sem_desoneracao",
) -> DeterministicAuditReport:
    """Atalho funcional para executar a Camada 2 sobre um NormalizedWorkbook."""
    auditor = DeterministicAuditor(uf=uf, regime=regime)
    return auditor.audit(workbook)
