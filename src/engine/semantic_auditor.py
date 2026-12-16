"""Camada 3 — Motor Semântico (Checklist R01–R18, Conflitos, Memorial e LLM JSON Schema).

Opera sobre a saída estruturada da Camada 1 + resumo da Camada 2 (evitando
duplicar ou contradizer a matemática), aplicando as 18 regras de itens ocultos
residenciais (R01–R18), detecção de conflitos semânticos, cruzamento com
memorial descritivo e integração opcional com LLM via Structured Outputs.
"""

from __future__ import annotations

import json
import os
import re
import unicodedata
from typing import Protocol, runtime_checkable

from pydantic import BaseModel, Field

from src.engine.eap_classifier import EAPClassificationReport, EAPClassifier
from src.engine.models import (
    CERTAINTY_LABELS,
    AuditFinding,
    CertaintyCode,
    DeterministicAuditReport,
    Severity,
)
from src.ingestion.models import NormalizedBudgetItem, NormalizedWorkbook
from src.knowledge.loader import BaseLogicaServicos, load_base_logica


def _norm(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    plain = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", plain).strip().lower()


def _has_any(text_norm: str, keywords: list[str]) -> bool:
    for kw in keywords:
        kw_norm = _norm(kw)
        if not kw_norm:
            continue
        # Correspondência por expressão completa evita falsos positivos por
        # fragmentos dentro de outras palavras.
        if re.search(rf"(?<![a-z0-9]){re.escape(kw_norm)}(?![a-z0-9])", text_norm):
            return True
    return False


class SemanticFindingDraft(BaseModel):
    """Schema estrito exigido na saída estruturada (JSON Schema) da LLM."""

    regra_codigo: str = Field(..., description="Código da regra (R01..R18 ou SEM-CONFLITO / SEM-MEMORIAL).")
    titulo: str
    descricao: str
    grau_certeza: CertaintyCode
    severidade: Severity
    item_id: str | None = None
    aba_celula: str | None = None
    evidencia_literal: str = Field(..., min_length=5)
    estimativa_risco_brl: float | None = None
    pergunta_negociacao: str = Field(..., min_length=5)


class SemanticLLMResponse(BaseModel):
    """Envelope JSON Schema estrito para respostas da Camada 3 via API LLM."""

    achados: list[SemanticFindingDraft] = Field(default_factory=list)


class SemanticAuditReport(BaseModel):
    """Relatório consolidado da Camada 3."""

    arquivo: str
    eap: EAPClassificationReport
    llm_utilizada: bool = False
    achados: list[AuditFinding] = Field(default_factory=list)


@runtime_checkable
class StructuredLLMClient(Protocol):
    """Contrato plugável para qualquer cliente LLM com saída estruturada Pydantic."""

    def generate_structured(self, prompt: str, response_schema: type[SemanticLLMResponse]) -> SemanticLLMResponse: ...


class GeminiStructuredClient:
    """Adaptador leve para Google Gemini API com Structured Outputs (JSON Schema).

    Requer pacote `google-genai` e variável de ambiente `GEMINI_API_KEY`.
    """

    def __init__(self, model: str = "gemini-2.5-flash", api_key: str | None = None) -> None:
        self.model = model
        self.api_key = api_key or os.environ.get("GEMINI_API_KEY")

    def generate_structured(self, prompt: str, response_schema: type[SemanticLLMResponse]) -> SemanticLLMResponse:
        if not self.api_key:
            raise RuntimeError("GEMINI_API_KEY não configurada para chamadas à Camada 3 LLM.")
        try:
            from google import genai
            from google.genai import types
        except ImportError as exc:
            raise RuntimeError("Pacote 'google-genai' não instalado. Instale com: pip install google-genai") from exc

        client = genai.Client(api_key=self.api_key)
        response = client.models.generate_content(
            model=self.model,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=response_schema,
                temperature=0.1,
            ),
        )
        return response_schema.model_validate_json(response.text)


def build_semantic_prompt(
    workbook: NormalizedWorkbook,
    eap_report: EAPClassificationReport,
    deterministic_report: DeterministicAuditReport | None,
    base_logica: BaseLogicaServicos,
    memorial: NormalizedWorkbook | None = None,
) -> str:
    """Monta prompt estruturado e enxuto para a LLM (Camada 3)."""
    eap_summary = [
        {"grupo": f"{g.codigo} - {g.nome}", "itens": g.qtd_itens, "total_brl": g.total_brl, "pct": g.participacao_pct}
        for g in eap_report.resumo_grupos
        if g.qtd_itens > 0
    ]
    items_compact = [
        {
            "item": i.item_numero,
            "codigo": i.codigo,
            "desc": i.descricao,
            "und": i.unidade,
            "qtd": i.quantidade,
            "total": i.total_com_bdi or i.total_sem_bdi,
        }
        for i in workbook.itens[:150]
    ]
    det_summary = [
        {"regra": f.regra_codigo, "item": f.item_id, "titulo": f.titulo}
        for f in (deterministic_report.achados if deterministic_report else [])
    ]
    checklist = [
        {"id": r.id, "nome": r.nome, "condicao": r.condicao_verificacao, "normas": r.normas_referencia}
        for r in base_logica.regras_ocultas_r01_r18
    ]
    memorial_text = ""
    if memorial and memorial.secoes_texto:
        memorial_text = "\n".join(f"## {s.titulo}\n{s.conteudo[:800]}" for s in memorial.secoes_texto[:10])

    return (
        "Você é um auditor sênior de Engenharia Civil (SINAPI-PR / ABNT). "
        "Analise o orçamento residencial abaixo SEM duplicar nem contradizer os achados da Camada 2.\n"
        "Aplique o Checklist R01–R18, detecte conflitos semânticos entre itens e cruze com o Memorial (se fornecido).\n"
        "Retorne estritamente JSON no schema solicitado com evidência literal obrigatória.\n\n"
        f"RESUMO EAP:\n{json.dumps(eap_summary, ensure_ascii=False)}\n\n"
        f"ITENS DO ORÇAMENTO:\n{json.dumps(items_compact, ensure_ascii=False)}\n\n"
        f"ACHADOS JÁ DETECTADOS NA CAMADA 2 (NÃO DUPLICAR):\n{json.dumps(det_summary, ensure_ascii=False)}\n\n"
        f"CHECKLIST R01–R18:\n{json.dumps(checklist, ensure_ascii=False)}\n\n"
        + (f"MEMORIAL DESCRITIVO:\n{memorial_text}\n" if memorial_text else "")
    )


class SemanticAuditor:
    """Executor da Camada 3 (Checklist R01–R18 + Conflitos + Memorial + LLM plugável)."""

    def __init__(
        self,
        *,
        base_logica: BaseLogicaServicos | None = None,
        llm_client: StructuredLLMClient | None = None,
    ) -> None:
        self.base_logica = base_logica or load_base_logica()
        self.eap_classifier = EAPClassifier(self.base_logica)
        self.llm_client = llm_client

    def audit(
        self,
        workbook: NormalizedWorkbook,
        *,
        deterministic_report: DeterministicAuditReport | None = None,
        memorial: NormalizedWorkbook | None = None,
    ) -> SemanticAuditReport:
        eap_report = self.eap_classifier.classify_workbook(workbook)
        findings: list[AuditFinding] = []
        counter = 0

        existing_det_rules = {f.regra_codigo for f in (deterministic_report.achados if deterministic_report else [])}
        existing_det_titles = " ".join(_norm(f.titulo) for f in (deterministic_report.achados if deterministic_report else []))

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
            status_verificacao: str = "informacao_insuficiente",
        ) -> None:
            nonlocal counter
            counter += 1
            findings.append(
                AuditFinding(
                    id=f"S-{counter:03d}",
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
                    camada_origem="CAMADA_3_SEMANTICA",
                    status_verificacao=status_verificacao,
                )
            )

        # 1) Checklist R01–R18 sobre os itens e texto do orçamento
        self._run_r01_r18_checklist(workbook, existing_det_rules, existing_det_titles, add_finding)

        # 2) Conflitos semânticos entre itens
        self._check_semantic_conflicts(workbook, add_finding)

        # 3) Cruzamento contra Memorial Descritivo (quando anexado)
        if memorial is not None:
            self._check_memorial_cross_reference(workbook, memorial, add_finding)

        # 4) Enriquecimento via LLM com JSON Schema estrito (quando cliente fornecido)
        llm_used = False
        if self.llm_client is not None:
            prompt = build_semantic_prompt(workbook, eap_report, deterministic_report, self.base_logica, memorial)
            llm_resp = self.llm_client.generate_structured(prompt, SemanticLLMResponse)
            llm_used = True
            seen_keys = {(f.regra_codigo, _norm(f.titulo)[:40]) for f in findings}
            for draft in llm_resp.achados:
                key = (draft.regra_codigo, _norm(draft.titulo)[:40])
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                add_finding(
                    regra_codigo=draft.regra_codigo,
                    titulo=draft.titulo,
                    descricao=draft.descricao,
                    grau_certeza=draft.grau_certeza,
                    severidade=draft.severidade,
                    item_id=draft.item_id,
                    aba_celula=draft.aba_celula,
                    evidencia_literal=draft.evidencia_literal,
                    estimativa_risco_brl=draft.estimativa_risco_brl,
                    pergunta_negociacao=draft.pergunta_negociacao,
                )

        return SemanticAuditReport(
            arquivo=workbook.arquivo,
            eap=eap_report,
            llm_utilizada=llm_used,
            achados=findings,
        )

    def _run_r01_r18_checklist(
        self,
        wb: NormalizedWorkbook,
        existing_det_rules: set[str],
        existing_det_titles: str,
        add_finding,
    ) -> None:
        item_texts = [(_item, _norm(f"{_item.descricao} {_item.grupo_origem or ''}")) for _item in wb.itens]
        all_item_text = " ".join(text for _, text in item_texts)
        if not all_item_text.strip():
            all_item_text = " ".join(_norm(f"{section.titulo} {section.conteudo}") for section in wb.secoes_texto)
        if not all_item_text.strip():
            return

        for regra in self.base_logica.regras_ocultas_r01_r18:
            # Evita duplicar R11 se DET-06 já flagrou ausência de DR/DPS
            if regra.id == "R11" and "DET-06" in existing_det_rules and ("dr" in existing_det_titles or "dps" in existing_det_titles):
                continue

            # Gatilho e atendimento devem ser avaliados no mesmo contexto,
            # evitando que um item de outra disciplina silencie a regra.
            relevant_texts = [txt for _, txt in item_texts if _has_any(txt, regra.palavras_chave_gatilho)]
            trigger_text = " ".join(relevant_texts) if relevant_texts else all_item_text
            if not _has_any(trigger_text, regra.palavras_chave_gatilho):
                continue

            presence_terms = regra.palavras_chave_presenca + regra.palavras_chave_equivalentes
            present = _has_any(trigger_text, presence_terms)
            if not present:
                evidence_source = " | ".join(relevant_texts[:3]) if relevant_texts else all_item_text[:500]
                add_finding(
                    regra_codigo=regra.id,
                    titulo=f"Possível omissão: {regra.nome}",
                    descricao=f"{regra.condicao_verificacao} (Referências: {', '.join(regra.normas_referencia)}).",
                    grau_certeza=regra.grau_certeza_padrao,  # type: ignore[arg-type]
                    severidade=regra.severidade,
                    evidencia_literal=(
                        f"Trecho analisado: {evidence_source[:260]}. "
                        f"Gatilho: {', '.join(regra.palavras_chave_gatilho[:3])}; "
                        f"não localizado: {', '.join(regra.palavras_chave_presenca[:4])}."
                    ),
                    pergunta_negociacao=regra.pergunta_negociacao_template,
                    status_verificacao="omissao_provavel",
                )

    def _check_semantic_conflicts(self, wb: NormalizedWorkbook, add_finding) -> None:
        has_valvula_descarga = False
        has_caixa_acoplada = False
        valvula_item: NormalizedBudgetItem | None = None
        acoplada_item: NormalizedBudgetItem | None = None

        for item in wb.itens:
            desc = _norm(item.descricao)
            grp = _norm(item.grupo_origem or "")
            loc = f"{item.aba_origem}!L{item.linha_origem}" if item.aba_origem and item.linha_origem else None

            if "eletrocalha" in desc and ("pluvial" in grp or "aguas pluviais" in grp or "drenagem" in grp):
                add_finding(
                    regra_codigo="SEM-CONFLITO",
                    titulo="Incoerência de disciplina: eletrocalha lançada na rede pluvial",
                    descricao=f"O item '{item.descricao}' (insumo elétrico) está alocado no grupo '{item.grupo_origem}'.",
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=loc,
                    evidencia_literal=f"Item='{item.descricao}' no grupo='{item.grupo_origem}'",
                    pergunta_negociacao="Confirmar se o item de eletrocalha foi lançado por engano no grupo de águas pluviais.",
                )

            if "caixa de aterramento" in desc and ("esgoto" in grp or "sanitario" in grp):
                add_finding(
                    regra_codigo="SEM-CONFLITO",
                    titulo="Incoerência de disciplina: caixa de aterramento lançada no esgoto",
                    descricao=f"O item '{item.descricao}' (elétrica) está alocado no grupo hidrossanitário '{item.grupo_origem}'.",
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=loc,
                    evidencia_literal=f"Item='{item.descricao}' no grupo='{item.grupo_origem}'",
                    pergunta_negociacao="Confirmar se deveria ser caixa de inspeção de esgoto em vez de caixa de aterramento elétrico.",
                )

            if ("agua fria" in desc or "soldavel marrom" in desc) and ("pluvial" in grp or "esgoto" in grp):
                add_finding(
                    regra_codigo="SEM-CONFLITO",
                    titulo="Tubulação de água fria especificada em rede de esgoto/pluvial",
                    descricao=f"O item '{item.descricao}' usa especificação de água fria dentro do grupo '{item.grupo_origem}' (NBR 5626 / NBR 8160).",
                    grau_certeza="GC1_ERRO_COMPROVADO",
                    severidade="alta",
                    item_id=item.item_numero or item.codigo,
                    aba_celula=loc,
                    evidencia_literal=f"Item='{item.descricao}' no grupo='{item.grupo_origem}'",
                    pergunta_negociacao="A tubulação de esgoto/pluvial utilizará série normal/reforçada (NBR 8160) em vez de tubo soldável de água fria?",
                )

            if "valvula de descarga" in desc:
                has_valvula_descarga = True
                valvula_item = item
            if "caixa acoplada" in desc:
                has_caixa_acoplada = True
                acoplada_item = item

        if has_valvula_descarga and has_caixa_acoplada and valvula_item and acoplada_item:
            add_finding(
                regra_codigo="SEM-CONFLITO",
                titulo="Possível duplicidade de sistema de descarga (Válvula + Caixa Acoplada)",
                descricao=(
                    f"O orçamento inclui simultaneamente '{valvula_item.descricao}' e '{acoplada_item.descricao}', "
                    f"sistemas de descarga normalmente excludentes para o mesmo ponto sanitário."
                ),
                grau_certeza="GC3_DISTORCAO_COMERCIAL",
                severidade="media",
                item_id=f"{valvula_item.item_numero or ''} / {acoplada_item.item_numero or ''}".strip(" /"),
                evidencia_literal=f"Coexistência de '{valvula_item.descricao}' e '{acoplada_item.descricao}'",
                pergunta_negociacao="Os banheiros utilizarão bacia com caixa acoplada ou válvula de descarga? Evitar cobrança duplicada.",
            )

    def _check_memorial_cross_reference(
        self,
        wb: NormalizedWorkbook,
        memorial: NormalizedWorkbook,
        add_finding,
    ) -> None:
        memorial_text = " ".join(_norm(f"{s.titulo} {s.conteudo}") for s in memorial.secoes_texto)
        budget_text = " ".join(_norm(i.descricao) for i in wb.itens)
        if not memorial_text.strip() or not budget_text.strip():
            return

        # Cruza exigências explícitas do memorial com itens do orçamento via regras R01–R18
        for regra in self.base_logica.regras_ocultas_r01_r18:
            mentioned_in_memorial = _has_any(memorial_text, regra.palavras_chave_presenca)
            present_in_budget = _has_any(budget_text, regra.palavras_chave_presenca)
            if mentioned_in_memorial and not present_in_budget:
                add_finding(
                    regra_codigo="SEM-MEMORIAL",
                    titulo=f"Divergência Memorial × Planilha: {regra.nome}",
                    descricao=(
                        f"O Memorial Descritivo ({memorial.arquivo}) exige explicitamente elemento associado a "
                        f"'{regra.nome}' ({regra.id}), mas o item não foi localizado na planilha orçamentária."
                    ),
                    grau_certeza="GC2_OMISSAO_PROVAVEL",
                    severidade="alta",
                    evidencia_literal=f"Presente no Memorial '{memorial.arquivo}' e ausente na planilha '{wb.arquivo}' (regra {regra.id})",
                    status_verificacao="omissao_provavel",
                    pergunta_negociacao=f"O Memorial Descritivo prevê '{regra.nome}', porém o item não consta na planilha. Ele será incluído sem aditivo?",
                )
