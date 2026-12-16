"""Modelos Pydantic de saída dos motores de auditoria (Camadas 2, 3 e 3.5)."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field

Severity = Literal["baixa", "media", "alta", "critica"]
CertaintyCode = Literal[
    "GC1_ERRO_COMPROVADO",
    "GC2_OMISSAO_PROVAVEL",
    "GC3_DISTORCAO_COMERCIAL",
    "GC4_RISCO_CONDICIONADO",
]
AuditLayer = Literal[
    "CAMADA_2_DETERMINISTICA",
    "CAMADA_3_SEMANTICA",
    "CAMADA_3_5_ENTREVISTA",
]

CERTAINTY_LABELS: dict[CertaintyCode, str] = {
    "GC1_ERRO_COMPROVADO": "Erro Comprovado na Planilha",
    "GC2_OMISSAO_PROVAVEL": "Omissão Provável pelo Checklist R01–R18",
    "GC3_DISTORCAO_COMERCIAL": "Distorção Comercial / Tabelação",
    "GC4_RISCO_CONDICIONADO": "Risco Condicionado a Projeto Não Anexado",
}


class AuditFinding(BaseModel):
    """Apontamento rastreável; status separa ausência textual de omissão confirmada."""

    status_verificacao: Literal[
        "omissao_confirmada",
        "omissao_provavel",
        "nao_aplicavel",
        "incluido_em_composicao",
        "informacao_insuficiente",
    ] = "informacao_insuficiente"
    """Apontamento de auditoria com evidência dupla obrigatória e grau de certeza."""

    id: str
    regra_codigo: str
    titulo: str
    descricao: str
    grau_certeza: CertaintyCode
    grau_certeza_rotulo: str
    severidade: Severity
    item_id: str | None = None
    aba_celula: str | None = None
    evidencia_literal: str
    estimativa_risco_brl: float | None = None
    pergunta_negociacao: str | None = None
    camada_origem: AuditLayer = "CAMADA_2_DETERMINISTICA"


class CurvaABCItem(BaseModel):
    """Linha recalculada da Curva ABC (Pareto 80/15/5)."""

    ordem: int
    item_numero: str | None = None
    codigo: str | None = None
    descricao: str
    valor_total: float
    participacao_pct: float
    acumulado_pct: float
    faixa: Literal["A", "B", "C"]


class CurvaABCResult(BaseModel):
    """Resultado consolidado da reconstrução da Curva ABC."""

    total_geral: float
    qtd_faixa_a: int = 0
    qtd_faixa_b: int = 0
    qtd_faixa_c: int = 0
    itens: list[CurvaABCItem] = Field(default_factory=list)


class DeterministicAuditReport(BaseModel):
    """Relatório estruturado da Camada 2 (Motor Determinístico — custo API R$ 0,00)."""

    arquivo: str
    modo_triagem: str | None = None
    uf_referencia: str = "PR"
    regime_referencia: str = "sem_desoneracao"
    total_itens_analisados: int = 0
    total_sem_bdi_recalculado: float = 0.0
    total_com_bdi_recalculado: float = 0.0
    bdi_declarado_pct: float | None = None
    bdi_efetivo_global_pct: float | None = None
    achados: list[AuditFinding] = Field(default_factory=list)
    curva_abc: CurvaABCResult = Field(default_factory=lambda: CurvaABCResult(total_geral=0.0))
    resumo_por_regra: dict[str, int] = Field(default_factory=dict)
    resumo_por_severidade: dict[str, int] = Field(default_factory=dict)
