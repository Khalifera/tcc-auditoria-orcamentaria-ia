"""Camada 3.5 — Entrevista Diagnóstica Interativa (Human-in-the-Loop Conversacional).

Separa rigorosamente Erros Comprovados de Ambiguidades Contextuais antes do
parecer final, gera 3 a 6 perguntas objetivas de 1 clique e recalibra todos os
apontamentos na taxonomia estrita de 4 graus de certeza, descartando falsos
alarmes justificados por restrições reais da obra ou legislação municipal.
"""

from __future__ import annotations

from pydantic import BaseModel, Field

from src.engine.models import CERTAINTY_LABELS, AuditFinding, CertaintyCode
from src.knowledge.loader import BaseLogicaServicos, PerguntaEntrevista, load_base_logica


class InterviewSession(BaseModel):
    """Estado pré-parecer da Camada 3.5 com separação cognitiva e perguntas de 1 clique."""

    arquivo: str
    erros_comprovados: list[AuditFinding] = Field(default_factory=list)
    ambiguidades_contextuais: list[AuditFinding] = Field(default_factory=list)
    perguntas: list[PerguntaEntrevista] = Field(default_factory=list)


class DismissedFinding(BaseModel):
    """Registro auditável de um alerta descartado após confirmação contextual do usuário."""

    achado: AuditFinding
    pergunta_id: str
    resposta_usuario: str
    motivo_descarte: str


class FinalAuditReport(BaseModel):
    """Parecer final consolidado após a Entrevista Diagnóstica (4 graus de certeza)."""

    arquivo: str
    respostas_entrevista: dict[str, str] = Field(default_factory=dict)
    achados_finais: list[AuditFinding] = Field(default_factory=list)
    achados_por_grau_certeza: dict[str, list[AuditFinding]] = Field(default_factory=dict)
    achados_descartados: list[DismissedFinding] = Field(default_factory=list)
    falsos_positivos_evitados: int = 0
    risco_total_estimado_brl: float = 0.0


class DiagnosticInterviewEngine:
    """Motor conversacional da Camada 3.5 guiado pela Base Lógica de Serviços."""

    def __init__(self, base_logica: BaseLogicaServicos | None = None) -> None:
        self.base_logica = base_logica or load_base_logica()
        self._contextual_rules = {
            r.id for r in self.base_logica.regras_ocultas_r01_r18 if r.requer_entrevista_contextual
        }

    def prepare_interview(
        self,
        arquivo: str,
        findings: list[AuditFinding],
        *,
        has_complementary_projects: bool = False,
    ) -> InterviewSession:
        """Separa Erros Comprovados de Ambiguidades Contextuais e seleciona 3–6 perguntas."""
        erros_comprovados: list[AuditFinding] = []
        ambiguidades: list[AuditFinding] = []

        for f in findings:
            is_contextual = (
                f.regra_codigo in self._contextual_rules
                or f.grau_certeza == "GC4_RISCO_CONDICIONADO"
                or (not has_complementary_projects and f.regra_codigo in {"R03", "R05", "R11", "R17"})
            )
            if is_contextual and f.grau_certeza != "GC1_ERRO_COMPROVADO":
                ambiguidades.append(f)
            else:
                erros_comprovados.append(f)

        ambiguous_rule_ids = {f.regra_codigo for f in ambiguidades}
        cfg = self.base_logica.entrevista_diagnostica_camada_3_5

        # Prioriza perguntas que impactam diretamente as ambiguidades detectadas
        scored_questions: list[tuple[int, int, PerguntaEntrevista]] = []
        for idx, q in enumerate(cfg.perguntas):
            overlap = len(ambiguous_rule_ids.intersection(q.regras_impactadas))
            # Sempre prioriza tipologia e projetos complementares quando projetos não foram anexados
            bonus = 1 if (not has_complementary_projects and q.id in {"Q01_TIPOLOGIA_OBRA", "Q02_PROJETOS_COMPLEMENTARES"}) else 0
            scored_questions.append((overlap + bonus, -idx, q))

        scored_questions.sort(reverse=True)
        selected = [q for score, _, q in scored_questions if score > 0][: cfg.max_perguntas]

        # Garante o mínimo de perguntas (3) configurado na base lógica
        if len(selected) < cfg.min_perguntas:
            selected_ids = {q.id for q in selected}
            for q in cfg.perguntas:
                if q.id not in selected_ids:
                    selected.append(q)
                    selected_ids.add(q.id)
                if len(selected) >= cfg.min_perguntas:
                    break

        return InterviewSession(
            arquivo=arquivo,
            erros_comprovados=erros_comprovados,
            ambiguidades_contextuais=ambiguidades,
            perguntas=selected[: cfg.max_perguntas],
        )

    def apply_interview_answers(
        self,
        session: InterviewSession,
        answers: dict[str, str | int],
    ) -> FinalAuditReport:
        """Recalibra os apontamentos com base nas respostas de 1 clique do usuário."""
        question_map = {q.id: q for q in self.base_logica.entrevista_diagnostica_camada_3_5.perguntas}
        resolved_answers: dict[str, str] = {}

        for q_id, ans in answers.items():
            q = question_map.get(q_id)
            if isinstance(ans, int) and q is not None and 0 <= ans < len(q.opcoes):
                resolved_answers[q_id] = q.opcoes[ans]
            else:
                resolved_answers[q_id] = str(ans)

        # Determina regras a descartar ou reclassificar para GC4 com base nas respostas
        dismiss_rules: dict[str, tuple[str, str, str]] = {}
        condition_to_gc4_rules: dict[str, tuple[str, str]] = {}

        ans_q01 = resolved_answers.get("Q01_TIPOLOGIA_OBRA", "").lower()
        if "térrea" in ans_q01 or "terrea" in ans_q01:
            dismiss_rules["R12"] = (
                "Q01_TIPOLOGIA_OBRA",
                resolved_answers["Q01_TIPOLOGIA_OBRA"],
                "Obra térrea sem trabalho em altura > 3 m dispensa andaime fachadeiro.",
            )
        elif "reforma" in ans_q01:
            dismiss_rules["R02"] = (
                "Q01_TIPOLOGIA_OBRA",
                resolved_answers["Q01_TIPOLOGIA_OBRA"],
                "Reforma em imóvel existente já dispõe de ligações de água e energia.",
            )
            dismiss_rules["R06"] = (
                "Q01_TIPOLOGIA_OBRA",
                resolved_answers["Q01_TIPOLOGIA_OBRA"],
                "Reforma/manutenção sem construção de nova alvenaria estrutural dispensa encunhamento sob vigas/lajes.",
            )
            dismiss_rules["R07"] = (
                "Q01_TIPOLOGIA_OBRA",
                resolved_answers["Q01_TIPOLOGIA_OBRA"],
                "Reforma em vãos já existentes dispensa execução de novas vergas e contravergas em alvenaria.",
            )

        ans_q02 = resolved_answers.get("Q02_PROJETOS_COMPLEMENTARES", "").lower()
        if "estimativa preliminar" in ans_q02 or "não foram anexados" in ans_q02 or "nao foram anexados" in ans_q02:
            for r_id in ("R03", "R05", "R11", "R17"):
                condition_to_gc4_rules[r_id] = (
                    "Q02_PROJETOS_COMPLEMENTARES",
                    "Dimensionamento condicionado à apresentação dos projetos executivos complementares.",
                )

        ans_q03 = resolved_answers.get("Q03_CANTEIRO_LOGRADOURO_CURITIBA", "").lower()
        if "reforma interna" in ans_q03 or "responsabilidade do proprietário" in ans_q03:
            dismiss_rules["R01"] = (
                "Q03_CANTEIRO_LOGRADOURO_CURITIBA",
                resolved_answers["Q03_CANTEIRO_LOGRADOURO_CURITIBA"],
                "Retirada de entulho confirmada sob responsabilidade do proprietário / reforma interna rápida.",
            )
            dismiss_rules.setdefault(
                "R02",
                (
                    "Q03_CANTEIRO_LOGRADOURO_CURITIBA",
                    resolved_answers["Q03_CANTEIRO_LOGRADOURO_CURITIBA"],
                    "Canteiro de reforma interna dispensa instalações provisórias de lote vazio.",
                ),
            )

        ans_q04 = resolved_answers.get("Q04_DIVISA_AGUAS_PLUVIAIS_PASSEIO", "").lower()
        if "isolada com recuos" in ans_q04:
            condition_to_gc4_rules["R09"] = (
                "Q04_DIVISA_AGUAS_PLUVIAIS_PASSEIO",
                "Edificação isolada com recuos; conferir necessidade de calhas/rufos conforme projeto arquitetônico.",
            )

        ans_q05 = resolved_answers.get("Q05_PADRAO_ENTRADA_EXISTENTE", "").lower()
        if "já existe instalado" in ans_q05 or "ja existe instalado" in ans_q05:
            dismiss_rules["R18"] = (
                "Q05_PADRAO_ENTRADA_EXISTENTE",
                resolved_answers["Q05_PADRAO_ENTRADA_EXISTENTE"],
                "Padrão de entrada de energia já existente e compatível no imóvel.",
            )

        ans_q06 = resolved_answers.get("Q06_SOLUCOES_ATIPICAS_REFORMA", "").lower()
        if "restrições físicas" in ans_q06 or "restricoes fisicas" in ans_q06:
            for r_id in ("R06", "R11", "R15"):
                condition_to_gc4_rules.setdefault(
                    r_id,
                    (
                        "Q06_SOLUCOES_ATIPICAS_REFORMA",
                        "Restrição física legítima de reforma/estrutura aparente informada pelo usuário.",
                    ),
                )

        final_findings: list[AuditFinding] = []
        dismissed: list[DismissedFinding] = []

        for f in list(session.erros_comprovados) + list(session.ambiguidades_contextuais):
            if f.grau_certeza == "GC1_ERRO_COMPROVADO":
                final_findings.append(f)
                continue

            if f.regra_codigo in dismiss_rules:
                q_id, ans_txt, motivo = dismiss_rules[f.regra_codigo]
                dismissed.append(
                    DismissedFinding(
                        achado=f,
                        pergunta_id=q_id,
                        resposta_usuario=ans_txt,
                        motivo_descarte=motivo,
                    )
                )
                continue

            if f.regra_codigo in condition_to_gc4_rules:
                _, nota = condition_to_gc4_rules[f.regra_codigo]
                updated = f.model_copy(
                    update={
                        "grau_certeza": "GC4_RISCO_CONDICIONADO",
                        "grau_certeza_rotulo": CERTAINTY_LABELS["GC4_RISCO_CONDICIONADO"],
                        "descricao": f"{f.descricao} [Camada 3.5: {nota}]",
                        "camada_origem": "CAMADA_3_5_ENTREVISTA",
                    }
                )
                final_findings.append(updated)
            else:
                final_findings.append(f)

        grouped: dict[str, list[AuditFinding]] = {label: [] for label in CERTAINTY_LABELS.values()}
        for f in final_findings:
            grouped.setdefault(f.grau_certeza_rotulo, []).append(f)

        risco_total = round(
            sum(f.estimativa_risco_brl for f in final_findings if f.estimativa_risco_brl is not None),
            2,
        )

        return FinalAuditReport(
            arquivo=session.arquivo,
            respostas_entrevista=resolved_answers,
            achados_finais=final_findings,
            achados_por_grau_certeza=grouped,
            achados_descartados=dismissed,
            falsos_positivos_evitados=len(dismissed),
            risco_total_estimado_brl=risco_total,
        )
