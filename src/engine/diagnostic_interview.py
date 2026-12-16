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
    justificativa_usuario: str = ""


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
            # Só pergunta o que tem relação com os apontamentos desta auditoria.
            # Não força perguntas genéricas para completar um número mínimo.
            scored_questions.append((overlap, -idx, q))

        scored_questions.sort(reverse=True)
        selected = [q for score, _, q in scored_questions if score > 0][: cfg.max_perguntas]

        # Entrevista vazia é válida quando não há ambiguidades que exijam contexto.
        return InterviewSession(
            arquivo=arquivo,
            erros_comprovados=erros_comprovados,
            ambiguidades_contextuais=ambiguidades,
            perguntas=selected[: cfg.max_perguntas],
        )

    def build_follow_up_questions(
        self, session: InterviewSession, answers: dict[str, str | int]
    ) -> list[PerguntaEntrevista]:
        """Cria perguntas condicionais para validar respostas que poderiam retirar riscos."""
        base_questions = {q.id: q for q in self.base_logica.entrevista_diagnostica_camada_3_5.perguntas}
        resolved: dict[str, str] = {}
        for q_id, answer in answers.items():
            question = base_questions.get(q_id)
            if isinstance(answer, int) and question and 0 <= answer < len(question.opcoes):
                resolved[q_id] = question.opcoes[answer].casefold()
            else:
                resolved[q_id] = str(answer).casefold()

        followups: list[PerguntaEntrevista] = []
        q03 = resolved.get("Q03_CANTEIRO_LOGRADOURO_CURITIBA", "")
        if "responsabilidade do proprietário" in q03 or "responsabilidade do proprietario" in q03:
            followups.append(PerguntaEntrevista(
                id="FQ01_RESPONSABILIDADE_ENTULHO", tema="Responsabilidade contratual",
                pergunta="A responsabilidade do proprietário pela retirada e destinação do entulho está expressamente definida no contrato ou memorial?",
                opcoes=["Sim, está expressamente prevista", "Não, a obrigação permanece com o empreiteiro", "Ainda não foi definida/documentada"],
                regras_impactadas=["R01"], referencia_normativa=["Escopo contratual e responsabilidade pela destinação de resíduos"],
                efeito_recalibracao="Só permite retirar R01 do risco quando a responsabilidade do proprietário estiver documentada."
            ))
        q05 = resolved.get("Q05_PADRAO_ENTRADA_EXISTENTE", "")
        if "já existe instalado" in q05 or "ja existe instalado" in q05:
            followups.append(PerguntaEntrevista(
                id="FQ02_PADRAO_COMPATIVEL", tema="Compatibilidade de infraestrutura",
                pergunta="A compatibilidade do padrão de entrada e da carga instalada foi verificada para os equipamentos previstos nesta obra?",
                opcoes=["Sim, foi verificada e não exige adequação", "Não, precisa de adequação/aumento de carga", "Não foi verificada"],
                regras_impactadas=["R18"], referencia_normativa=["Projeto elétrico e requisitos da concessionária"],
                efeito_recalibracao="Só permite retirar R18 quando a compatibilidade estiver efetivamente verificada."
            ))
        q01 = resolved.get("Q01_TIPOLOGIA_OBRA", "")
        if "reforma" in q01:
            followups.append(PerguntaEntrevista(
                id="FQ03_ESCOPO_REFORMA", tema="Delimitação do escopo",
                pergunta="Quais intervenções estão previstas nesta reforma/ampliação?",
                opcoes=["Somente acabamentos, sem alterar instalações ou paredes", "Alterações de paredes, vãos ou estrutura", "Alterações elétricas e/ou hidrossanitárias", "Mais de um dos grupos acima / escopo ainda indefinido"],
                regras_impactadas=["R02", "R06", "R07"], referencia_normativa=["Projetos e memorial descritivo da intervenção"],
                efeito_recalibracao="Delimita quais verificações complementares são pertinentes; não comprova omissão por si só."
            ))
        existing = {q.id for q in session.perguntas}
        return [q for q in followups if q.id not in existing]

    def apply_interview_answers(
        self,
        session: InterviewSession,
        answers: dict[str, str | int],
    ) -> FinalAuditReport:
        """Recalibra os apontamentos com base nas respostas de 1 clique do usuário."""
        question_map = {q.id: q for q in self.base_logica.entrevista_diagnostica_camada_3_5.perguntas}
        question_map.update({q.id: q for q in session.perguntas})
        resolved_answers: dict[str, str] = {}

        finding_decisions: dict[str, str] = {}
        finding_reasons: dict[str, str] = {}
        for q_id, ans in answers.items():
            if q_id.startswith("FINDING_REASON:"):
                finding_reasons[q_id.split(":", 1)[1]] = str(ans).strip()
                continue
            if q_id.startswith("FINDING:"):
                finding_decisions[q_id.split(":", 1)[1]] = str(ans).strip().lower()
                continue
            q = question_map.get(q_id)
            if isinstance(ans, int) and q is not None and 0 <= ans < len(q.opcoes):
                resolved_answers[q_id] = q.opcoes[ans]
            else:
                resolved_answers[q_id] = str(ans)

        # Determina regras a descartar ou reclassificar para GC4 com base nas respostas
        dismiss_rules: dict[str, tuple[str, str, str]] = {}
        condition_to_gc4_rules: dict[str, tuple[str, str]] = {}

        ans_q01 = resolved_answers.get("Q01_TIPOLOGIA_OBRA", "").lower()
        # Tipologia isolada não comprova inexistência de serviço: térrea pode ter
        # trabalho em altura e reforma pode exigir novas instalações/alvenaria.
        if ("térrea" in ans_q01 or "terrea" in ans_q01) and "sem trabalho em altura" in ans_q01:
            dismiss_rules["R12"] = (
                "Q01_TIPOLOGIA_OBRA",
                resolved_answers["Q01_TIPOLOGIA_OBRA"],
                "A resposta informa obra térrea sem trabalho em altura superior a 3 m; o alerta de andaime fachadeiro não se aplica a esse cenário declarado.",
            )
        elif "térrea" in ans_q01 or "terrea" in ans_q01:
            condition_to_gc4_rules["R12"] = (
                "Q01_TIPOLOGIA_OBRA",
                "Edificação térrea informada, mas a altura real dos serviços e a necessidade de proteção ainda precisam ser verificadas.",
            )
        elif "reforma" in ans_q01:
            for r_id in ("R02", "R06", "R07"):
                condition_to_gc4_rules[r_id] = (
                    "Q01_TIPOLOGIA_OBRA",
                    "Reforma/ampliação informada; confirmar quais instalações, paredes e vãos serão efetivamente executados.",
                )

        ans_q02 = resolved_answers.get("Q02_PROJETOS_COMPLEMENTARES", "").lower()
        if "estimativa preliminar" in ans_q02 or "não foram anexados" in ans_q02 or "nao foram anexados" in ans_q02:
            for r_id in ("R03", "R05", "R11", "R17"):
                condition_to_gc4_rules[r_id] = (
                    "Q02_PROJETOS_COMPLEMENTARES",
                    "Dimensionamento condicionado à apresentação dos projetos executivos complementares.",
                )

        ans_q03 = resolved_answers.get("Q03_CANTEIRO_LOGRADOURO_CURITIBA", "").lower()
        if "responsabilidade do proprietário" in ans_q03 or "responsabilidade do proprietario" in ans_q03:
            if resolved_answers.get("FQ01_RESPONSABILIDADE_ENTULHO", "").lower().startswith("sim"):
                dismiss_rules["R01"] = (
                    "Q03_CANTEIRO_LOGRADOURO_CURITIBA",
                    resolved_answers["Q03_CANTEIRO_LOGRADOURO_CURITIBA"],
                    "Responsabilidade do proprietário confirmada na entrevista condicional; conferir a cláusula contratual antes da contratação.",
                )
            condition_to_gc4_rules["R02"] = (
                "Q03_CANTEIRO_LOGRADOURO_CURITIBA",
                "Reforma interna informada; verificar se há necessidade de quadro/instalação temporária, sem presumir dispensa.",
            )

        ans_q04 = resolved_answers.get("Q04_DIVISA_AGUAS_PLUVIAIS_PASSEIO", "").lower()
        if "isolada com recuos" in ans_q04:
            condition_to_gc4_rules["R09"] = (
                "Q04_DIVISA_AGUAS_PLUVIAIS_PASSEIO",
                "Edificação isolada com recuos; conferir necessidade de calhas/rufos conforme projeto arquitetônico.",
            )

        ans_q05 = resolved_answers.get("Q05_PADRAO_ENTRADA_EXISTENTE", "").lower()
        if ("já existe instalado" in ans_q05 or "ja existe instalado" in ans_q05) and resolved_answers.get("FQ02_PADRAO_COMPATIVEL", "").lower().startswith("sim"):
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

            # Decisão explícita por apontamento: ausência confirmada só vira
            # GC1 após confirmação humana; não aplicável e incluso em composição
            # deixam de inflar o risco, mas permanecem rastreados no descarte.
            decision = finding_decisions.get(f.id)
            if decision in {"omissao_confirmada", "confirmar_omissao", "ausente"}:
                final_findings.append(f.model_copy(update={
                    "grau_certeza": "GC1_ERRO_COMPROVADO",
                    "grau_certeza_rotulo": CERTAINTY_LABELS["GC1_ERRO_COMPROVADO"],
                    "status_verificacao": "omissao_confirmada",
                    "camada_origem": "CAMADA_3_5_ENTREVISTA",
                    "descricao": f"{f.descricao} [Confirmado pelo usuário na entrevista.]",
                }))
                continue
            if decision in {"revisar", "informacao_insuficiente", "informação insuficiente"}:
                final_findings.append(f.model_copy(update={"status_verificacao": "informacao_insuficiente"}))
                continue
            if decision in {"nao_aplicavel", "não_aplicável"}:
                reason = finding_reasons.get(f.id, "")
                if len(reason) < 20:
                    raise ValueError(
                        f"Justifique por que o apontamento {f.id} não se aplica (mínimo de 20 caracteres)."
                    )
                dismissed.append(DismissedFinding(
                    achado=f.model_copy(update={"status_verificacao": "nao_aplicavel"}),
                    pergunta_id="CONFIRMACAO_INDIVIDUAL",
                    resposta_usuario=decision,
                    motivo_descarte="Usuário declarou o serviço não aplicável; a justificativa deve ser conferida com o escopo e os documentos contratuais.",
                    justificativa_usuario=reason,
                ))
                continue
            if decision in {"incluido_em_composicao", "incluído_em_composição", "equivalente"}:
                reason = finding_reasons.get(f.id, "")
                if len(reason) < 20:
                    raise ValueError(
                        f"Informe em qual item/composição o apontamento {f.id} está incluído (mínimo de 20 caracteres)."
                    )
                dismissed.append(DismissedFinding(
                    achado=f.model_copy(update={"status_verificacao": "incluido_em_composicao"}),
                    pergunta_id="CONFIRMACAO_INDIVIDUAL",
                    resposta_usuario=decision,
                    motivo_descarte="Usuário declarou inclusão em composição ou solução equivalente; conferir a composição, seus insumos e quantitativos.",
                    justificativa_usuario=reason,
                ))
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
