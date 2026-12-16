"""Loader validado (Pydantic) da Base Lógica de Serviços e consulta SINAPI-PR.

Carrega e valida `src/knowledge/base_logica_servicos.json` e fornece consulta
indexada à tabela oficial `SINAPI_Referência_2026_03.xlsx` (abas ISD, ICD,
ISE, CSD, CCD, CSE e Analítico) com filtro padrão para PR / Curitiba.
"""

from __future__ import annotations

import json
import sqlite3
from functools import lru_cache
from pathlib import Path
from typing import Any, Literal

import openpyxl
from pydantic import BaseModel, Field, model_validator

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_BASE_LOGICA_PATH = Path(__file__).resolve().parent / "base_logica_servicos.json"
DEFAULT_SQLITE_PATH = Path(__file__).resolve().parent / "cache" / "sinapi_pr_2026_03.sqlite"
DEFAULT_SINAPI_PATH = (
    PROJECT_ROOT
    / "01 — Planilhas e Dados Ativos"
    / "Bases Normativas e Referências Oficiais (Knowledge Base)"
    / "SINAPI_Referência_2026_03.xlsx"
)

SinapiRegime = Literal["sem_desoneracao", "com_desoneracao", "sem_encargos"]
SinapiSheetName = Literal["ISD", "ICD", "ISE", "CSD", "CCD", "CSE"]

SHEET_METADATA: dict[str, tuple[Literal["insumo", "composicao"], SinapiRegime]] = {
    "ISD": ("insumo", "sem_desoneracao"),
    "ICD": ("insumo", "com_desoneracao"),
    "ISE": ("insumo", "sem_encargos"),
    "CSD": ("composicao", "sem_desoneracao"),
    "CCD": ("composicao", "com_desoneracao"),
    "CSE": ("composicao", "sem_encargos"),
}

REGIME_TO_SHEETS: dict[SinapiRegime, tuple[SinapiSheetName, SinapiSheetName]] = {
    "sem_desoneracao": ("CSD", "ISD"),
    "com_desoneracao": ("CCD", "ICD"),
    "sem_encargos": ("CSE", "ISE"),
}

REQUIRED_CERTAINTY_LABELS = (
    "Erro Comprovado na Planilha",
    "Omissão Provável pelo Checklist R01–R18",
    "Distorção Comercial / Tabelação",
    "Risco Condicionado a Projeto Não Anexado",
)


# ---------------------------------------------------------------------------
# Modelos Pydantic — Base Lógica de Serviços
# ---------------------------------------------------------------------------


class RegiaoPadrao(BaseModel):
    uf: str = Field(..., min_length=2, max_length=2)
    municipio: str
    referencia_sinapi_competencia: str


class FonteNormativa(BaseModel):
    codigo: str
    titulo: str
    tipo: str
    arquivo_referencia: str | None = None


class MetadataBaseLogica(BaseModel):
    nome: str
    descricao: str
    regiao_padrao: RegiaoPadrao
    fontes_normativas: list[FonteNormativa] = Field(..., min_length=1)


class GrupoEAP(BaseModel):
    codigo: str = Field(..., pattern=r"^(0[1-9]|10)$")
    nome: str
    fase_macro: Literal["inicial", "intermediaria", "final"]
    descricao: str
    peso_tipico_min_pct: float = Field(..., ge=0.0, le=100.0)
    peso_tipico_max_pct: float = Field(..., ge=0.0, le=100.0)
    palavras_chave: list[str] = Field(..., min_length=1)
    normas_aplicaveis: list[str] = Field(..., min_length=1)

    @model_validator(mode="after")
    def _validate_weight_range(self) -> GrupoEAP:
        if self.peso_tipico_min_pct > self.peso_tipico_max_pct:
            raise ValueError(
                f"Peso mínimo ({self.peso_tipico_min_pct}) > máximo ({self.peso_tipico_max_pct}) no grupo {self.codigo}."
            )
        return self


class GrauCerteza(BaseModel):
    nivel: int = Field(..., ge=1, le=4)
    codigo: str
    rotulo: str
    descricao: str


class RegraOculta(BaseModel):
    id: str = Field(..., pattern=r"^R(0[1-9]|1[0-8])$")
    nome: str
    disciplina: str
    eap_grupo_codigo: str = Field(..., pattern=r"^(0[1-9]|10)$")
    normas_referencia: list[str] = Field(..., min_length=1)
    condicao_verificacao: str
    palavras_chave_presenca: list[str] = Field(..., min_length=1)
    palavras_chave_gatilho: list[str] = Field(..., min_length=1)
    palavras_chave_equivalentes: list[str] = Field(default_factory=list)
    severidade: Literal["baixa", "media", "alta", "critica"]
    grau_certeza_padrao: str
    requer_entrevista_contextual: bool
    pergunta_negociacao_template: str


class RegraDeterministica(BaseModel):
    id: str = Field(..., pattern=r"^DET-\d{2}$")
    nome: str
    categoria: str
    descricao: str
    severidade: Literal["baixa", "media", "alta", "critica"]
    grau_certeza: str
    normas_referencia: list[str] = Field(..., min_length=1)


class ParametrosBDI(BaseModel):
    faixa_residencial_min_pct: float = Field(..., gt=0.0)
    faixa_residencial_max_pct: float = Field(..., gt=0.0)
    tolerancia_divergencia_item_pp: float = Field(..., ge=0.0)


class ParametrosCurvaABC(BaseModel):
    faixa_a_limite_pct: float = 80.0
    faixa_b_limite_pct: float = 95.0
    faixa_c_limite_pct: float = 100.0


class ParametrosSinapiLookup(BaseModel):
    desvio_preco_alerta_ratio_min: float = Field(..., gt=0.0)
    desvio_preco_alerta_ratio_max: float = Field(..., gt=0.0)
    abas_insumos: list[str]
    abas_composicoes: list[str]
    aba_analitico: str


class ParametrosJogoPlanilha(BaseModel):
    desvio_etapas_iniciais_alerta_pct: float
    desvio_etapas_finais_alerta_pct: float


class ParametrosEletricaNBR5410(BaseModel):
    secao_minima_iluminacao_mm2: float
    secao_minima_forca_tomadas_mm2: float
    corrente_circuito_independente_a: float
    dr_corrente_residual_max_ma: float
    reserva_minima_qdc_pct: float


class ParametrosGerais(BaseModel):
    bdi: ParametrosBDI
    curva_abc: ParametrosCurvaABC
    sinapi_lookup: ParametrosSinapiLookup
    equalizacao_jogo_planilha: ParametrosJogoPlanilha
    eletrica_nbr5410: ParametrosEletricaNBR5410
    regex_exclusoes_sinapi: list[str] = Field(..., min_length=1)
    unidades_esperadas_por_servico: dict[str, list[str]]


class PerguntaEntrevista(BaseModel):
    id: str
    tema: str
    pergunta: str
    opcoes: list[str] = Field(..., min_length=2)
    regras_impactadas: list[str] = Field(..., min_length=1)
    referencia_normativa: list[str] = Field(..., min_length=1)
    efeito_recalibracao: str


class EntrevistaDiagnostica(BaseModel):
    min_perguntas: int = Field(..., ge=1)
    max_perguntas: int = Field(..., ge=1)
    perguntas: list[PerguntaEntrevista] = Field(..., min_length=3, max_length=6)


class BaseLogicaServicos(BaseModel):
    schema_version: str
    metadata: MetadataBaseLogica
    eap_residencial: list[GrupoEAP]
    graus_certeza: list[GrauCerteza]
    regras_ocultas_r01_r18: list[RegraOculta]
    regras_deterministicas: list[RegraDeterministica]
    parametros_gerais: ParametrosGerais
    entrevista_diagnostica_camada_3_5: EntrevistaDiagnostica

    @model_validator(mode="after")
    def _validate_integrity(self) -> BaseLogicaServicos:
        eap_codes = [g.codigo for g in self.eap_residencial]
        expected_eap = [f"{i:02d}" for i in range(1, 11)]
        if eap_codes != expected_eap:
            raise ValueError(f"EAP residencial deve conter exatamente os grupos 01..10; encontrado: {eap_codes}")

        certainty_codes = {g.codigo for g in self.graus_certeza}
        certainty_labels = tuple(g.rotulo for g in sorted(self.graus_certeza, key=lambda x: x.nivel))
        if certainty_labels != REQUIRED_CERTAINTY_LABELS:
            raise ValueError(
                f"Taxonomia de graus de certeza divergente do padrão obrigatório: {certainty_labels}"
            )

        rule_ids = [r.id for r in self.regras_ocultas_r01_r18]
        expected_rules = [f"R{i:02d}" for i in range(1, 19)]
        if rule_ids != expected_rules:
            raise ValueError(f"Checklist deve conter exatamente R01..R18; encontrado: {rule_ids}")

        valid_eap_set = set(eap_codes)
        for regra in self.regras_ocultas_r01_r18:
            if regra.eap_grupo_codigo not in valid_eap_set:
                raise ValueError(f"Regra {regra.id} aponta para EAP inválida: {regra.eap_grupo_codigo}")
            if regra.grau_certeza_padrao not in certainty_codes:
                raise ValueError(f"Regra {regra.id} usa grau de certeza inválido: {regra.grau_certeza_padrao}")

        for det in self.regras_deterministicas:
            if det.grau_certeza not in certainty_codes:
                raise ValueError(f"Regra {det.id} usa grau de certeza inválido: {det.grau_certeza}")

        valid_rule_set = set(rule_ids)
        for q in self.entrevista_diagnostica_camada_3_5.perguntas:
            invalid = [r for r in q.regras_impactadas if r not in valid_rule_set]
            if invalid:
                raise ValueError(f"Pergunta {q.id} referencia regras inexistentes: {invalid}")

        return self

    def get_regra_oculta(self, rule_id: str) -> RegraOculta | None:
        normalized = rule_id.strip().upper()
        for r in self.regras_ocultas_r01_r18:
            if r.id == normalized:
                return r
        return None

    def get_grupo_eap(self, codigo: str) -> GrupoEAP | None:
        normalized = codigo.strip().zfill(2)
        for g in self.eap_residencial:
            if g.codigo == normalized:
                return g
        return None


def load_base_logica(path: Path | str | None = None) -> BaseLogicaServicos:
    """Carrega e valida o arquivo JSON da Base Lógica de Serviços via Pydantic."""
    target = Path(path) if path is not None else DEFAULT_BASE_LOGICA_PATH
    raw = json.loads(target.read_text(encoding="utf-8"))
    return BaseLogicaServicos.model_validate(raw)


# ---------------------------------------------------------------------------
# Modelos Pydantic e Loader — SINAPI-PR (Referência 03/2026)
# ---------------------------------------------------------------------------


class SinapiItem(BaseModel):
    codigo: str
    tipo: Literal["insumo", "composicao"]
    aba: str
    regime: SinapiRegime
    uf: str
    localidade: str | None = None
    competencia: str | None = None
    grupo_ou_classificacao: str | None = None
    descricao: str
    unidade: str
    custo_unitario: float | None = None
    origem_preco_ou_as: str | float | None = None


class SinapiAnaliticoItem(BaseModel):
    tipo_item: str
    codigo_item: str
    descricao: str
    unidade: str
    coeficiente: float | None = None
    situacao: str | None = None


class SinapiComposicaoAnalitica(BaseModel):
    codigo: str
    grupo: str | None = None
    descricao: str
    unidade: str
    situacao: str | None = None
    itens: list[SinapiAnaliticoItem] = Field(default_factory=list)


def _normalize_code(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    text = str(value).strip()
    if not text:
        return None
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def _to_float(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("R$", "").strip()
    if not text or text in {"-", "--", "#N/A", "#NAME?"}:
        return None
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None



def _normalize_description(value: str) -> str:
    import re
    import unicodedata
    plain = "".join(ch for ch in unicodedata.normalize("NFKD", value or "") if not unicodedata.combining(ch)).casefold()
    return re.sub(r"[^a-z0-9]+", " ", plain).strip()


class SinapiReferenceLoader:
    """Loader otimizado para consultas ao SINAPI-PR (SQLite local + fallback XLSX)."""

    def __init__(
        self,
        xlsx_path: Path | str | None = None,
        *,
        sqlite_path: Path | str | None = None,
    ) -> None:
        self.xlsx_path = Path(xlsx_path) if xlsx_path is not None else DEFAULT_SINAPI_PATH
        self.sqlite_path = Path(sqlite_path) if sqlite_path is not None else DEFAULT_SQLITE_PATH
        if not self.sqlite_path.exists() and not self.xlsx_path.exists():
            raise FileNotFoundError(
                f"Nem índice SQLite ({self.sqlite_path}) nem planilha SINAPI ({self.xlsx_path}) foram encontrados."
            )
        self._sheet_cache: dict[tuple[str, str], dict[str, SinapiItem]] = {}
        self._encargos_cache: dict[tuple[str, str], dict[str, float | str | None]] = {}
        self._analitico_cache: dict[str, SinapiComposicaoAnalitica] | None = None
        self._indexed_ufs: set[str] | None = None

    def _has_sqlite_for_uf(self, uf: str) -> bool:
        if not self.sqlite_path.exists():
            return False
        if self._indexed_ufs is None:
            conn = sqlite3.connect(f"file:{self.sqlite_path}?mode=ro", uri=True)
            try:
                rows = conn.execute("SELECT DISTINCT uf FROM sinapi_encargos").fetchall()
                self._indexed_ufs = {str(r[0]).strip().upper() for r in rows}
            finally:
                conn.close()
        return uf.strip().upper() in self._indexed_ufs

    def _lookup_sheet_sqlite(self, code: str, sheet_key: str, uf_key: str) -> SinapiItem | None:
        conn = sqlite3.connect(f"file:{self.sqlite_path}?mode=ro", uri=True)
        try:
            row = conn.execute(
                """SELECT codigo, tipo, aba, regime, uf, localidade, competencia,
                          grupo_ou_classificacao, descricao, unidade, custo_unitario, origem_preco_ou_as
                   FROM sinapi_itens
                   WHERE aba = ? AND uf = ? AND codigo = ?""",
                (sheet_key, uf_key, code),
            ).fetchone()
        finally:
            conn.close()
        if row is None:
            return None
        extra: str | float | None = row[11]
        if row[1] == "composicao" and extra is not None:
            extra = _to_float(extra)
        return SinapiItem(
            codigo=row[0],
            tipo=row[1],
            aba=row[2],
            regime=row[3],
            uf=row[4],
            localidade=row[5],
            competencia=row[6],
            grupo_ou_classificacao=row[7],
            descricao=row[8],
            unidade=row[9],
            custo_unitario=row[10],
            origem_preco_ou_as=extra,
        )

    def _load_sheet_for_uf(self, sheet_name: str, uf: str) -> dict[str, SinapiItem]:
        sheet_key = sheet_name.strip().upper()
        uf_key = uf.strip().upper()
        cache_key = (sheet_key, uf_key)
        if cache_key in self._sheet_cache:
            return self._sheet_cache[cache_key]

        if sheet_key not in SHEET_METADATA:
            raise ValueError(
                f"Aba SINAPI não suportada para lookup direto: {sheet_name}. Use uma de {sorted(SHEET_METADATA)}."
            )

        tipo, regime = SHEET_METADATA[sheet_key]
        wb = openpyxl.load_workbook(self.xlsx_path, read_only=True, data_only=True)
        try:
            if sheet_key not in wb.sheetnames:
                raise ValueError(f"Aba '{sheet_key}' não encontrada em {self.xlsx_path.name}.")
            ws = wb[sheet_key]

            competencia: str | None = None
            localidade: str | None = None
            horista: float | None = None
            mensalista: float | None = None
            uf_col: int | None = None
            uf_row_idx = 10 if tipo == "insumo" else 9

            records: dict[str, SinapiItem] = {}

            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if row_idx == 3 and len(row) > 1 and row[1] is not None:
                    competencia = str(row[1]).strip()
                elif row_idx == 4 and uf_col is None:
                    for col_idx, cell in enumerate(row):
                        if cell is not None and str(cell).strip().upper() == uf_key:
                            uf_col = col_idx
                            break
                elif row_idx == 5 and uf_col is not None and len(row) > uf_col and row[uf_col] is not None:
                    localidade = str(row[uf_col]).strip()
                elif row_idx == 6 and uf_col is not None and len(row) > uf_col:
                    horista = _to_float(row[uf_col])
                elif row_idx == 7 and uf_col is not None and len(row) > uf_col:
                    mensalista = _to_float(row[uf_col])
                elif row_idx == uf_row_idx:
                    for col_idx, cell in enumerate(row):
                        if cell is not None and str(cell).strip().upper() == uf_key:
                            uf_col = col_idx
                            break
                elif row_idx >= 11:
                    if uf_col is None:
                        raise ValueError(f"UF '{uf_key}' não localizada na aba '{sheet_key}'.")
                    if len(row) < 4:
                        continue
                    code = _normalize_code(row[1])
                    desc = str(row[2]).strip() if row[2] is not None else ""
                    unit = str(row[3]).strip().upper() if row[3] is not None else ""
                    if not code or not desc:
                        continue

                    grupo = str(row[0]).strip() if row[0] is not None else None
                    custo = _to_float(row[uf_col]) if len(row) > uf_col else None
                    if tipo == "insumo":
                        extra = str(row[4]).strip() if len(row) > 4 and row[4] is not None else None
                    else:
                        extra = _to_float(row[uf_col + 1]) if len(row) > uf_col + 1 else None

                    records[code] = SinapiItem(
                        codigo=code,
                        tipo=tipo,
                        aba=sheet_key,
                        regime=regime,
                        uf=uf_key,
                        localidade=localidade,
                        competencia=competencia,
                        grupo_ou_classificacao=grupo,
                        descricao=desc,
                        unidade=unit,
                        custo_unitario=custo,
                        origem_preco_ou_as=extra,
                    )
        finally:
            wb.close()

        self._sheet_cache[cache_key] = records
        self._encargos_cache[cache_key] = {
            "uf": uf_key,
            "localidade": localidade,
            "competencia": competencia,
            "horista": horista,
            "mensalista": mensalista,
        }
        return records

    def lookup_sheet(
        self,
        codigo: str | int,
        sheet_name: SinapiSheetName,
        *,
        uf: str = "PR",
    ) -> SinapiItem | None:
        """Consulta um código diretamente em uma aba específica (ISD, ICD, ISE, CSD, CCD, CSE)."""
        norm_code = _normalize_code(codigo)
        if not norm_code:
            return None
        sheet_key = sheet_name.strip().upper()
        uf_key = uf.strip().upper()
        if sheet_key not in SHEET_METADATA:
            raise ValueError(
                f"Aba SINAPI não suportada para lookup direto: {sheet_name}. Use uma de {sorted(SHEET_METADATA)}."
            )
        if self._has_sqlite_for_uf(uf_key):
            return self._lookup_sheet_sqlite(norm_code, sheet_key, uf_key)
        table = self._load_sheet_for_uf(sheet_key, uf_key)
        return table.get(norm_code)

    def lookup_code(
        self,
        codigo: str | int,
        *,
        uf: str = "PR",
        regime: SinapiRegime = "sem_desoneracao",
        tipo: Literal["auto", "composicao", "insumo"] = "auto",
    ) -> SinapiItem | None:
        """Consulta código SINAPI em PR/Curitiba (padrão) para o regime informado."""
        comp_sheet, ins_sheet = REGIME_TO_SHEETS[regime]
        if tipo == "composicao":
            return self.lookup_sheet(codigo, comp_sheet, uf=uf)
        if tipo == "insumo":
            return self.lookup_sheet(codigo, ins_sheet, uf=uf)
        found = self.lookup_sheet(codigo, comp_sheet, uf=uf)
        if found is not None:
            return found
        return self.lookup_sheet(codigo, ins_sheet, uf=uf)


    def search_description(
        self,
        descricao: str,
        *,
        uf: str = "PR",
        regime: SinapiRegime = "sem_desoneracao",
        tipo: Literal["auto", "composicao", "insumo"] = "auto",
        unidade: str | None = None,
        limit: int = 10,
        min_score: float = 0.45,
    ) -> list[dict[str, Any]]:
        """Retorna candidatos por descrição; similaridade não confirma equivalência."""
        from difflib import SequenceMatcher

        query = _normalize_description(descricao)
        if not query:
            return []
        if tipo == "composicao":
            sheets = [REGIME_TO_SHEETS[regime][0]]
        elif tipo == "insumo":
            sheets = [REGIME_TO_SHEETS[regime][1]]
        else:
            sheets = list(REGIME_TO_SHEETS[regime])
        unit_key = (unidade or "").strip().upper()
        candidates: list[dict[str, Any]] = []
        for sheet in sheets:
            if self._has_sqlite_for_uf(uf):
                conn = sqlite3.connect(f"file:{self.sqlite_path}?mode=ro", uri=True)
                try:
                    rows = conn.execute(
                        """SELECT codigo, tipo, aba, regime, uf, localidade, competencia,
                                  grupo_ou_classificacao, descricao, unidade, custo_unitario, origem_preco_ou_as
                           FROM sinapi_itens WHERE aba = ? AND uf = ?""",
                        (sheet, uf.strip().upper()),
                    ).fetchall()
                finally:
                    conn.close()
                sheet_items = []
                for row in rows:
                    extra = row[11]
                    if row[1] == "composicao" and extra is not None:
                        extra = _to_float(extra)
                    sheet_items.append(SinapiItem(
                        codigo=row[0], tipo=row[1], aba=row[2], regime=row[3], uf=row[4],
                        localidade=row[5], competencia=row[6], grupo_ou_classificacao=row[7],
                        descricao=row[8], unidade=row[9], custo_unitario=row[10],
                        origem_preco_ou_as=extra,
                    ))
            else:
                sheet_items = list(self._load_sheet_for_uf(sheet, uf).values())

            for item in sheet_items:
                candidate = _normalize_description(item.descricao)
                query_tokens, candidate_tokens = set(query.split()), set(candidate.split())
                if not query_tokens or not candidate_tokens:
                    continue
                stop = {"de", "da", "do", "para", "com", "em", "e", "a", "o"}
                q_sig = query_tokens - stop
                c_sig = candidate_tokens - stop
                overlap = len(q_sig & c_sig) / max(1, len(q_sig))
                reverse_overlap = len(q_sig & c_sig) / max(1, len(c_sig))
                sequence = SequenceMatcher(None, query, candidate).ratio()
                score = 0.50 * sequence + 0.35 * overlap + 0.15 * reverse_overlap
                if unit_key and item.unidade.strip().upper() != unit_key:
                    score *= 0.55
                if score < min_score:
                    continue
                candidates.append({
                    "codigo": item.codigo, "tipo": item.tipo, "aba": item.aba,
                    "regime": item.regime, "uf": item.uf, "localidade": item.localidade,
                    "competencia": item.competencia, "descricao": item.descricao,
                    "unidade": item.unidade, "custo_unitario": item.custo_unitario,
                    "score_similaridade": round(score, 4),
                    "unidade_compativel": not unit_key or item.unidade.strip().upper() == unit_key,
                    "termos_consulta_cobertos": sorted(q_sig & c_sig),
                    "equivalencia_confirmada": False,
                })
        candidates.sort(key=lambda row: row["score_similaridade"], reverse=True)
        return candidates[:max(1, min(limit, 50))]

    def get_encargos_sociais(
        self,
        *,
        uf: str = "PR",
        regime: Literal["sem_desoneracao", "com_desoneracao"] = "sem_desoneracao",
    ) -> dict[str, float | str | None]:
        """Retorna os encargos sociais (Horista/Mensalista) e localidade da UF no SINAPI."""
        sheet_name: SinapiSheetName = "CSD" if regime == "sem_desoneracao" else "CCD"
        uf_key = uf.strip().upper()
        if self._has_sqlite_for_uf(uf_key):
            conn = sqlite3.connect(f"file:{self.sqlite_path}?mode=ro", uri=True)
            try:
                row = conn.execute(
                    "SELECT uf, localidade, competencia, horista, mensalista FROM sinapi_encargos WHERE aba = ? AND uf = ?",
                    (sheet_name, uf_key),
                ).fetchone()
            finally:
                conn.close()
            if row is not None:
                return {
                    "uf": row[0],
                    "localidade": row[1],
                    "competencia": row[2],
                    "horista": row[3],
                    "mensalista": row[4],
                }
        self._load_sheet_for_uf(sheet_name, uf_key)
        return dict(self._encargos_cache[(sheet_name, uf_key)])

    def lookup_analitico(self, codigo_composicao: str | int) -> SinapiComposicaoAnalitica | None:
        """Consulta a árvore analítica (composições/insumos e coeficientes) na aba 'Analítico'."""
        norm_code = _normalize_code(codigo_composicao)
        if not norm_code:
            return None

        if self.sqlite_path.exists():
            conn = sqlite3.connect(f"file:{self.sqlite_path}?mode=ro", uri=True)
            try:
                cab = conn.execute(
                    "SELECT codigo, grupo, descricao, unidade, situacao FROM sinapi_analitico_cabecalho WHERE codigo = ?",
                    (norm_code,),
                ).fetchone()
                if cab is None:
                    return None
                rows = conn.execute(
                    """SELECT tipo_item, codigo_item, descricao, unidade, coeficiente, situacao
                       FROM sinapi_analitico_itens
                       WHERE codigo_composicao = ?
                       ORDER BY id""",
                    (norm_code,),
                ).fetchall()
            finally:
                conn.close()
            return SinapiComposicaoAnalitica(
                codigo=cab[0],
                grupo=cab[1],
                descricao=cab[2],
                unidade=cab[3],
                situacao=cab[4],
                itens=[
                    SinapiAnaliticoItem(
                        tipo_item=r[0],
                        codigo_item=r[1],
                        descricao=r[2],
                        unidade=r[3],
                        coeficiente=r[4],
                        situacao=r[5],
                    )
                    for r in rows
                ],
            )

        if self._analitico_cache is None:
            self._analitico_cache = self._load_analitico()
        return self._analitico_cache.get(norm_code)

    def _load_analitico(self) -> dict[str, SinapiComposicaoAnalitica]:
        wb = openpyxl.load_workbook(self.xlsx_path, read_only=True, data_only=True)
        result: dict[str, SinapiComposicaoAnalitica] = {}
        try:
            if "Analítico" not in wb.sheetnames:
                raise ValueError(f"Aba 'Analítico' não encontrada em {self.xlsx_path.name}.")
            ws = wb["Analítico"]
            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if row_idx < 11 or len(row) < 6:
                    continue
                comp_code = _normalize_code(row[1])
                if not comp_code:
                    continue
                tipo_item = str(row[2]).strip().upper() if row[2] is not None else ""
                if not tipo_item:
                    result[comp_code] = SinapiComposicaoAnalitica(
                        codigo=comp_code,
                        grupo=str(row[0]).strip() if row[0] is not None else None,
                        descricao=str(row[4]).strip() if row[4] is not None else "",
                        unidade=str(row[5]).strip().upper() if row[5] is not None else "",
                        situacao=str(row[7]).strip() if len(row) > 7 and row[7] is not None else None,
                        itens=[],
                    )
                else:
                    parent = result.get(comp_code)
                    if parent is None:
                        parent = SinapiComposicaoAnalitica(
                            codigo=comp_code,
                            grupo=str(row[0]).strip() if row[0] is not None else None,
                            descricao="",
                            unidade="",
                            itens=[],
                        )
                        result[comp_code] = parent
                    item_code = _normalize_code(row[3]) or ""
                    parent.itens.append(
                        SinapiAnaliticoItem(
                            tipo_item=tipo_item,
                            codigo_item=item_code,
                            descricao=str(row[4]).strip() if row[4] is not None else "",
                            unidade=str(row[5]).strip().upper() if row[5] is not None else "",
                            coeficiente=_to_float(row[6]) if len(row) > 6 else None,
                            situacao=str(row[7]).strip() if len(row) > 7 and row[7] is not None else None,
                        )
                    )
        finally:
            wb.close()
        return result


@lru_cache(maxsize=2)
def _get_default_sinapi_loader(xlsx_path_str: str, sqlite_path_str: str) -> SinapiReferenceLoader:
    return SinapiReferenceLoader(xlsx_path=xlsx_path_str, sqlite_path=sqlite_path_str)


def consultar_sinapi(
    codigo: str | int,
    *,
    uf: str = "PR",
    regime: SinapiRegime = "sem_desoneracao",
    tipo: Literal["auto", "composicao", "insumo"] = "auto",
    xlsx_path: Path | str | None = None,
    sqlite_path: Path | str | None = None,
) -> SinapiItem | None:
    """Atalho com cache para consultar um código no SINAPI-PR (Curitiba)."""
    resolved_xlsx = str(Path(xlsx_path).resolve()) if xlsx_path is not None else str(DEFAULT_SINAPI_PATH.resolve())
    resolved_sqlite = (
        str(Path(sqlite_path).resolve()) if sqlite_path is not None else str(DEFAULT_SQLITE_PATH.resolve())
    )
    loader = _get_default_sinapi_loader(resolved_xlsx, resolved_sqlite)
    return loader.lookup_code(codigo, uf=uf, regime=regime, tipo=tipo)
