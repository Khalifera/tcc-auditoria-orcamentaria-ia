"""Modelos Pydantic da Camada 1 (Ingestão e Higienização) e Passo 0 (Triagem)."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


TriageMode = Literal["MODO_A_ANALITICO", "MODO_B_SIMPLIFICADO"]
FileKind = Literal["xlsx", "csv", "pdf", "docx"]


class CellDateAnomaly(BaseModel):
    """Registra células com objeto date/datetime em colunas técnicas (para DET-04)."""

    aba: str
    celula: str
    linha: int
    coluna: int
    valor_iso: str
    contexto_linha: str = ""


class NormalizedBudgetItem(BaseModel):
    """Linha normalizada de serviço ou insumo extraída de Excel, CSV ou PDF."""

    item_numero: str | None = None
    codigo: str | None = None
    banco: str | None = None
    descricao: str
    unidade: str | None = None
    quantidade: float | None = None
    preco_unitario_sem_bdi: float | None = None
    preco_unitario_com_bdi: float | None = None
    total_sem_bdi: float | None = None
    total_com_bdi: float | None = None
    bdi_item_pct: float | None = None
    grupo_origem: str | None = None
    aba_origem: str | None = None
    linha_origem: int | None = None
    pagina_origem: int | None = None
    formulas: dict[str, str] = Field(default_factory=dict)


class NormalizedRow(BaseModel):
    """Linha limpa de uma aba, preservando índice original, valores e fórmulas."""

    linha_excel: int
    valores: list[Any]
    formulas: dict[int, str] = Field(default_factory=dict)


class NormalizedSheet(BaseModel):
    """Representação higienizada de uma aba de planilha (visível ou oculta)."""

    nome: str
    sheet_state: str = "visible"
    visivel: bool = True
    linhas_originais: int = 0
    colunas_originais: int = 0
    linhas_uteis: int = 0
    colunas_uteis: int = 0
    colunas_mantidas_indices: list[int] = Field(default_factory=list)
    cabecalho: list[str] = Field(default_factory=list)
    linhas: list[NormalizedRow] = Field(default_factory=list)
    celulas_com_data_suspeita: list[CellDateAnomaly] = Field(default_factory=list)


class NormalizedDocumentSection(BaseModel):
    """Seção textual estruturada extraída de PDF ou DOCX (ex.: memorial descritivo)."""

    titulo: str
    conteudo: str
    pagina: int | None = None


class TriageResult(BaseModel):
    """Resultado do Passo 0 — Triagem de Maturidade (Modo A vs. Modo B)."""

    modo: TriageMode
    confianca: float = Field(..., ge=0.0, le=1.0)
    motivos: list[str] = Field(default_factory=list)
    possui_codigos_referencia: bool = False
    possui_quantitativos_e_unidades: bool = False
    possui_precos_unitarios: bool = False
    total_itens_estruturados: int = 0


class NormalizedWorkbook(BaseModel):
    """Saída canônica da Camada 1 para qualquer artefato de entrada (XLSX, CSV, PDF, DOCX)."""

    arquivo: str
    tipo_arquivo: FileKind
    abas: list[NormalizedSheet] = Field(default_factory=list)
    abas_ocultas: list[str] = Field(default_factory=list)
    aba_orcamento_principal: str | None = None
    itens: list[NormalizedBudgetItem] = Field(default_factory=list)
    secoes_texto: list[NormalizedDocumentSection] = Field(default_factory=list)
    total_sem_bdi_extraido: float | None = None
    total_com_bdi_extraido: float | None = None
    bdi_declarado_pct: float | None = None
    triagem: TriageResult | None = None
