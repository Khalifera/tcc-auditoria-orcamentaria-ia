"""Testes unitários do Sprint 3 — EAP 10 grupos, Camada 3 (Semântica) e Camada 3.5 (Entrevista)."""

from __future__ import annotations

import pytest

from src.engine import (
    AuditFinding,
    CERTAINTY_LABELS,
    DiagnosticInterviewEngine,
    EAPClassifier,
    SemanticAuditor,
    SemanticFindingDraft,
    SemanticLLMResponse,
    audit_deterministic,
)
from src.ingestion import NormalizedBudgetItem, NormalizedDocumentSection, NormalizedWorkbook
from src.engine.equalizer import _deduplicated_risk_total
from src.engine.semantic_auditor import _has_any, _norm


class _MockLLMClient:
    """Mock determinístico de cliente LLM com saída estruturada Pydantic."""

    def __init__(self, drafts: list[SemanticFindingDraft]) -> None:
        self._drafts = drafts
        self.last_prompt: str = ""

    def generate_structured(self, prompt: str, response_schema: type[SemanticLLMResponse]) -> SemanticLLMResponse:
        self.last_prompt = prompt
        return response_schema(achados=self._drafts)


def _sample_residential_workbook() -> NormalizedWorkbook:
    return NormalizedWorkbook(
        arquivo="obra_residencial_sintetica.xlsx",
        tipo_arquivo="xlsx",
        bdi_declarado_pct=25.0,
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="ESCAVACAO MANUAL DE VALAS E SAPATAS DE FUNDACAO",
                unidade="M3",
                quantidade=15.0,
                preco_unitario_sem_bdi=60.0,
                total_sem_bdi=900.0,
                grupo_origem="FUNDACOES",
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="VIGA BALDRAME EM CONCRETO ARMADO FCK 25 MPA",
                unidade="M3",
                quantidade=8.0,
                preco_unitario_sem_bdi=650.0,
                total_sem_bdi=5200.0,
                grupo_origem="FUNDACOES",
            ),
            NormalizedBudgetItem(
                item_numero="2.1",
                descricao="ALVENARIA DE VEDACAO EM BLOCO CERAMICO",
                unidade="M2",
                quantidade=180.0,
                preco_unitario_sem_bdi=85.0,
                total_sem_bdi=15300.0,
                grupo_origem="ESTRUTURA E ALVENARIA",
            ),
            NormalizedBudgetItem(
                item_numero="3.1",
                descricao="JANELA DE ALUMINIO DE CORRER 1,50 X 1,20",
                unidade="UN",
                quantidade=6.0,
                preco_unitario_sem_bdi=700.0,
                total_sem_bdi=4200.0,
                grupo_origem="ESQUADRIAS",
            ),
            NormalizedBudgetItem(
                item_numero="4.1",
                descricao="REBOCO EXTERNO DE FACHADA COM ARGAMASSA",
                unidade="M2",
                quantidade=120.0,
                preco_unitario_sem_bdi=45.0,
                total_sem_bdi=5400.0,
                grupo_origem="REVESTIMENTOS",
            ),
            NormalizedBudgetItem(
                item_numero="5.1",
                descricao="QUADRO DE DISTRIBUICAO DIN PARA 16 DISJUNTORES",
                unidade="UN",
                quantidade=1.0,
                preco_unitario_sem_bdi=300.0,
                total_sem_bdi=300.0,
                grupo_origem="INSTALACOES ELETRICAS",
            ),
        ],
    )


def test_eap_classifier_maps_items_into_10_groups() -> None:
    wb = _sample_residential_workbook()
    report = EAPClassifier().classify_workbook(wb)

    assert len(report.resumo_grupos) == 10
    assert report.total_geral_brl == pytest.approx(31300.0)
    assert sum(g.participacao_pct for g in report.resumo_grupos) == pytest.approx(100.0, abs=0.2)

    assert report.get_group("02").qtd_itens == 2  # Fundações
    assert report.get_group("03").qtd_itens == 1  # Alvenaria
    assert report.get_group("06").qtd_itens == 1  # Elétricas
    assert report.get_group("07").qtd_itens == 1  # Revestimentos
    assert report.get_group("08").qtd_itens == 1  # Esquadrias


def test_eap_classifier_enriched_residential_renovation_vocabulary() -> None:
    clf = EAPClassifier()
    samples = [
        ("INSTALACAO DE REDE FRIGORIGENA E DRENO PARA AR CONDICIONADO", "05"),
        ("EXECUCAO DE CORTINEIRO EMBUTIDO E SANCA DE GESSO", "07"),
        ("FORNECIMENTO E INSTALACAO DE TAMPOS E PEITORIS EM GRANITO", "07"),
        ("FORNECIMENTO DE PAISAGISMO E GRAMA", "09"),
        ("SERVICO DE LIMPEZA FINA E REMOCAO DE TAPUME", "10"),
    ]
    for desc, expected_code in samples:
        res = clf.classify_item(NormalizedBudgetItem(descricao=desc, unidade="VB", quantidade=1.0, total_sem_bdi=1000.0))
        assert res.eap_codigo == expected_code, f"'{desc}' classificado em {res.eap_codigo}, esperado {expected_code}"


def test_semantic_auditor_r01_r18_and_deduplication_with_layer_2() -> None:
    wb = _sample_residential_workbook()
    det_report = audit_deterministic(wb)
    sem_report = SemanticAuditor().audit(wb, deterministic_report=det_report)

    found_rules = {f.regra_codigo for f in sem_report.achados}
    # Deve detectar omissões reais no orçamento sintético
    assert "R01" in found_rules  # bota-fora/entulho ausente com escavação/alvenaria
    assert "R04" in found_rules  # impermeabilização de baldrame ausente
    assert "R07" in found_rules  # vergas/contravergas ausentes com janela/alvenaria
    assert "R12" in found_rules  # andaime ausente com reboco de fachada
    assert "R18" in found_rules  # padrão de entrada ausente com QDC

    # R11 não deve ser duplicada porque DET-06 já flagrou ausência de DR/DPS na Camada 2
    assert any(f.regra_codigo == "DET-06" for f in det_report.achados)
    assert "R11" not in found_rules


def test_r08_triggers_for_bathroom_without_waterproofing() -> None:
    wb = NormalizedWorkbook(
        arquivo="banheiro_sem_imperm.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="BACIA SANITARIA COM CAIXA ACOPLADA (BANHEIROS)",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=500.0,
                total_sem_bdi=1000.0,
            )
        ],
    )
    sem = SemanticAuditor().audit(wb)
    assert any(f.regra_codigo == "R08" for f in sem.achados)


def test_semantic_auditor_conflicts_and_memorial_cross_check() -> None:
    wb = NormalizedWorkbook(
        arquivo="conflitos.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="SUPORTE DE ELETROCALHA GALVANIZADA",
                unidade="UN",
                quantidade=10.0,
                preco_unitario_sem_bdi=25.0,
                total_sem_bdi=250.0,
                grupo_origem="AGUAS PLUVIAIS",
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="CAIXA DE ATERRAMENTO EM PVC",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=40.0,
                total_sem_bdi=80.0,
                grupo_origem="ESGOTO SANITARIO",
            ),
            NormalizedBudgetItem(
                item_numero="2.1",
                descricao="BACIA SANITARIA COM CAIXA ACOPLADA",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=450.0,
                total_sem_bdi=900.0,
                grupo_origem="LOUCAS E METAIS",
            ),
            NormalizedBudgetItem(
                item_numero="2.2",
                descricao="VALVULA DE DESCARGA METALICA 1.1/2",
                unidade="UN",
                quantidade=2.0,
                preco_unitario_sem_bdi=280.0,
                total_sem_bdi=560.0,
                grupo_origem="LOUCAS E METAIS",
            ),
        ],
    )
    memorial = NormalizedWorkbook(
        arquivo="memorial.docx",
        tipo_arquivo="docx",
        secoes_texto=[
            NormalizedDocumentSection(
                titulo="Impermeabilização",
                conteudo="Todas as áreas molhadas de banheiro e box deverão receber argamassa polimérica.",
            )
        ],
    )

    sem_report = SemanticAuditor().audit(wb, memorial=memorial)
    conflitos = [f for f in sem_report.achados if f.regra_codigo == "SEM-CONFLITO"]
    mem_diffs = [f for f in sem_report.achados if f.regra_codigo == "SEM-MEMORIAL"]

    assert len(conflitos) == 3
    assert any("eletrocalha" in f.titulo.lower() for f in conflitos)
    assert any("aterramento" in f.titulo.lower() for f in conflitos)
    assert any("descarga" in f.titulo.lower() for f in conflitos)
    assert len(mem_diffs) >= 1


def test_semantic_auditor_with_mock_llm_structured_output() -> None:
    wb = _sample_residential_workbook()
    mock_client = _MockLLMClient(
        drafts=[
            SemanticFindingDraft(
                regra_codigo="R15",
                titulo="Pintura externa de fachada não contemplada",
                descricao="Há reboco de fachada sem item correspondente de selador e pintura externa.",
                grau_certeza="GC2_OMISSAO_PROVAVEL",
                severidade="alta",
                evidencia_literal="Item 4.1 prevê reboco de fachada (120 m²) sem pintura externa.",
                estimativa_risco_brl=4800.0,
                pergunta_negociacao="A pintura externa com selador acrílico está incluída no contrato?",
            )
        ]
    )
    sem_report = SemanticAuditor(llm_client=mock_client).audit(wb)

    assert sem_report.llm_utilizada is True
    assert "CHECKLIST R01–R18" in mock_client.last_prompt
    assert any(f.titulo == "Pintura externa de fachada não contemplada" and f.estimativa_risco_brl == 4800.0 for f in sem_report.achados)


def test_diagnostic_interview_separates_and_recalibrates_false_positives() -> None:
    wb = _sample_residential_workbook()
    det_report = audit_deterministic(wb)
    sem_report = SemanticAuditor().audit(wb, deterministic_report=det_report)

    # Adiciona um erro comprovado GC1 para confirmar que NUNCA é descartado pela entrevista
    erro_gc1 = AuditFinding(
        id="F-999",
        regra_codigo="DET-01",
        titulo="Divergência aritmética comprovada",
        descricao="Erro matemático objetivo.",
        grau_certeza="GC1_ERRO_COMPROVADO",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC1_ERRO_COMPROVADO"],
        severidade="critica",
        evidencia_literal="10 * 100 != 1500",
        estimativa_risco_brl=500.0,
    )

    all_findings = [erro_gc1] + det_report.achados + sem_report.achados
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview(wb.arquivo, all_findings, has_complementary_projects=False)

    assert 3 <= len(session.perguntas) <= 6
    assert any(f.id == "F-999" for f in session.erros_comprovados)
    assert any(f.regra_codigo == "R12" for f in session.ambiguidades_contextuais)
    assert any(f.regra_codigo == "R18" for f in session.ambiguidades_contextuais)

    # Usuário responde em 1 clique: casa térrea, projetos preliminares, reforma interna/entulho próprio, padrão já existente
    initial_answers = {
        "Q01_TIPOLOGIA_OBRA": 0,  # Casa térrea nova -> descarta R12 (andaime)
        "Q02_PROJETOS_COMPLEMENTARES": 1,  # Estimativa preliminar -> R03/R05 viram GC4
        "Q03_CANTEIRO_LOGRADOURO_CURITIBA": 2,  # Responsabilidade de entulho declarada
        "Q05_PADRAO_ENTRADA_EXISTENTE": 1,  # Padrão existente declarado
    }
    session.perguntas.extend(engine.build_follow_up_questions(session, initial_answers))
    final_report = engine.apply_interview_answers(session, {
        **initial_answers,
        "FQ01_RESPONSABILIDADE_ENTULHO": 0,
        "FQ02_PADRAO_COMPATIVEL": 0,
    })

    dismissed_rules = {d.achado.regra_codigo for d in final_report.achados_descartados}
    assert {"R01", "R18"}.issubset(dismissed_rules)
    assert "R12" in dismissed_rules
    assert not any(f.regra_codigo == "R12" for f in final_report.achados_finais)
    assert final_report.falsos_positivos_evitados >= 2

    # GC1 permanece intacto no parecer final
    assert any(f.id == "F-999" for f in final_report.achados_por_grau_certeza["Erro Comprovado na Planilha"])

    # R03 e R05 foram reclassificados para GC4 (Risco Condicionado a Projeto Não Anexado)
    gc4_rules = {f.regra_codigo for f in final_report.achados_por_grau_certeza["Risco Condicionado a Projeto Não Anexado"]}
    assert "R03" in gc4_rules or "R05" in gc4_rules

    # Todas as 4 categorias de grau de certeza estão presentes no agrupamento final
    assert set(final_report.achados_por_grau_certeza.keys()) == set(CERTAINTY_LABELS.values())


def test_diagnostic_interview_renovation_dismisses_new_build_rules() -> None:
    findings = [
        AuditFinding(
            id="F-1",
            regra_codigo="R02",
            titulo="Ligações provisórias",
            descricao="Omissão de ligações provisórias.",
            grau_certeza="GC2_OMISSAO_PROVAVEL",
            grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
            severidade="media",
            evidencia_literal="Gatilho R02",
        ),
        AuditFinding(
            id="F-2",
            regra_codigo="R06",
            titulo="Encunhamento de alvenaria",
            descricao="Omissão de encunhamento.",
            grau_certeza="GC2_OMISSAO_PROVAVEL",
            grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
            severidade="media",
            evidencia_literal="Gatilho R06",
        ),
        AuditFinding(
            id="F-3",
            regra_codigo="R07",
            titulo="Vergas e contravergas",
            descricao="Omissão de vergas.",
            grau_certeza="GC2_OMISSAO_PROVAVEL",
            grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
            severidade="alta",
            evidencia_literal="Gatilho R07",
        ),
    ]
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("reforma.pdf", findings, has_complementary_projects=False)
    final_report = engine.apply_interview_answers(session, {"Q01_TIPOLOGIA_OBRA": 2})  # Reforma / ampliação
    dismissed_ids = {d.achado.regra_codigo for d in final_report.achados_descartados}
    assert dismissed_ids == set()
    remaining = {f.regra_codigo for f in final_report.achados_finais}
    assert remaining == {"R02", "R06", "R07"}
    assert all(f.grau_certeza == "GC4_RISCO_CONDICIONADO" for f in final_report.achados_finais)
    assert final_report.falsos_positivos_evitados == 0



def test_checklist_marks_absence_as_probable_not_confirmed_and_accepts_equivalents() -> None:
    wb = NormalizedWorkbook(
        arquivo="teste_equivalencias.xlsx",
        tipo_arquivo="xlsx",
        itens=[
            NormalizedBudgetItem(
                item_numero="1.1",
                descricao="ESCAVAÇÃO MANUAL DE VALA PARA FUNDAÇÃO",
                unidade="M3",
                quantidade=4,
                total_sem_bdi=400,
            ),
            NormalizedBudgetItem(
                item_numero="1.2",
                descricao="PINTURA ASFÁLTICA NO BALDRAME",
                unidade="M2",
                quantidade=20,
                total_sem_bdi=600,
            ),
        ],
    )
    report = SemanticAuditor().audit(wb)
    assert not any(f.regra_codigo == "R04" for f in report.achados)
    r01 = [f for f in report.achados if f.regra_codigo == "R01"]
    assert r01
    assert all(f.status_verificacao == "omissao_provavel" for f in r01)
    assert all(f.grau_certeza != "GC1_ERRO_COMPROVADO" for f in r01)



def test_interview_allows_human_confirmation_and_non_applicability_per_finding() -> None:
    finding = AuditFinding(
        id="F-R12",
        regra_codigo="R12",
        titulo="Possível omissão de proteção coletiva",
        descricao="Há serviço em altura sem item correspondente.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta",
        evidencia_literal="Reboco externo sem andaime localizado.",
        estimativa_risco_brl=1200.0,
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("fachada.xlsx", [finding])

    confirmed = engine.apply_interview_answers(session, {"FINDING:F-R12": "omissao_confirmada"})
    assert confirmed.achados_finais[0].grau_certeza == "GC1_ERRO_COMPROVADO"
    assert confirmed.achados_finais[0].status_verificacao == "omissao_confirmada"

    not_applicable = engine.apply_interview_answers(session, {
        "FINDING:F-R12": "nao_aplicavel",
        "FINDING_REASON:F-R12": "A fachada não terá serviço em altura neste escopo.",
    })
    assert not_applicable.achados_finais == []
    assert not_applicable.achados_descartados[0].achado.status_verificacao == "nao_aplicavel"
    assert not_applicable.falsos_positivos_evitados == 1


def test_equalizer_deduplicates_same_rule_and_item_even_with_different_wording() -> None:
    first = AuditFinding(
        id="F-1", regra_codigo="R11", titulo="Ausência de DR",
        descricao="Proteção diferencial não localizada.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta", item_id="3.2",
        evidencia_literal="Quadro elétrico sem dispositivo DR.", estimativa_risco_brl=900.0,
    )
    duplicate = first.model_copy(update={
        "id": "F-2", "titulo": "Proteção elétrica incompleta",
        "evidencia_literal": "Quadro sem DR, conforme checklist.",
        "estimativa_risco_brl": 1100.0,
    })
    assert _deduplicated_risk_total([first, duplicate]) == pytest.approx(1100.0)



def test_semantic_keyword_matching_uses_complete_terms() -> None:
    text = _norm("Calhamento da fachada e instalação de calhas metálicas.")
    assert _has_any(text, ["calhas"])
    assert not _has_any(text, ["calha"])



def test_interview_does_not_force_irrelevant_questions() -> None:
    finding = AuditFinding(
        id="F-GC1", regra_codigo="DET-01", titulo="Erro aritmético",
        descricao="Divergência objetiva no cálculo.",
        grau_certeza="GC1_ERRO_COMPROVADO",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC1_ERRO_COMPROVADO"],
        severidade="critica", evidencia_literal="10 x 100 difere do total informado.",
    )
    session = DiagnosticInterviewEngine().prepare_interview("orcamento.xlsx", [finding])
    assert session.perguntas == []
    assert session.erros_comprovados == [finding]


def test_review_decision_overrides_global_rule_dismissal() -> None:
    finding = AuditFinding(
        id="F-R01-REVIEW", regra_codigo="R01", titulo="Remoção de entulho",
        descricao="Possível ausência de transporte/destinação de resíduos.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="media", evidencia_literal="Escavação prevista sem item de retirada.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("obra.xlsx", [finding])
    report = engine.apply_interview_answers(session, {
        "Q03_CANTEIRO_LOGRADOURO_CURITIBA": 2,
        "FINDING:F-R01-REVIEW": "revisar",
    })
    assert report.achados_descartados == []
    assert report.achados_finais[0].status_verificacao == "informacao_insuficiente"


def test_non_applicable_decision_requires_auditable_reason() -> None:
    finding = AuditFinding(
        id="F-R09", regra_codigo="R09", titulo="Drenagem pluvial",
        descricao="Possível ausência de calhas.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta", evidencia_literal="Cobertura descrita sem drenagem localizada.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("casa.xlsx", [finding])
    with pytest.raises(ValueError, match="mínimo de 20 caracteres"):
        engine.apply_interview_answers(session, {"FINDING:F-R09": "nao_aplicavel"})



def test_generic_renovation_answer_does_not_automatically_dismiss_debris_finding() -> None:
    finding = AuditFinding(
        id="F-R01-CONDO", regra_codigo="R01", titulo="Retirada de entulho",
        descricao="Possível ausência de transporte e destinação de resíduos.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="media", evidencia_literal="Serviços geradores de resíduos sem retirada localizada.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("reforma.xlsx", [finding])
    report = engine.apply_interview_answers(session, {"Q03_CANTEIRO_LOGRADOURO_CURITIBA": 1})
    assert report.achados_descartados == []
    assert report.achados_finais[0].regra_codigo == "R01"


def test_included_in_composition_requires_identification_of_composition() -> None:
    finding = AuditFinding(
        id="F-R04-COMP", regra_codigo="R04", titulo="Impermeabilização",
        descricao="Possível ausência de impermeabilização de baldrame.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta", evidencia_literal="Baldrame previsto sem sistema impermeabilizante localizado.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("fundacao.xlsx", [finding])
    report = engine.apply_interview_answers(session, {
        "FINDING:F-R04-COMP": "incluido_em_composicao",
        "FINDING_REASON:F-R04-COMP": "Item 2.4 inclui pintura asfáltica no baldrame.",
    })
    assert report.achados_finais == []
    assert report.achados_descartados[0].justificativa_usuario.startswith("Item 2.4")


def test_conditional_followups_validate_owner_responsibility_before_dismissing_debris() -> None:
    finding = AuditFinding(
        id="F-R01-FOLLOWUP", regra_codigo="R01", titulo="Retirada de entulho",
        descricao="Possível ausência de transporte e destinação de resíduos.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="media", evidencia_literal="Serviços geradores de resíduos sem retirada localizada.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("reforma.xlsx", [finding])
    initial_answers = {"Q03_CANTEIRO_LOGRADOURO_CURITIBA": 2}
    followups = engine.build_follow_up_questions(session, initial_answers)
    assert [q.id for q in followups] == ["FQ01_RESPONSABILIDADE_ENTULHO"]

    session.perguntas.extend(followups)
    unresolved = engine.apply_interview_answers(session, initial_answers)
    assert unresolved.achados_descartados == []
    assert unresolved.achados_finais[0].regra_codigo == "R01"

    confirmed = engine.apply_interview_answers(session, {
        **initial_answers,
        "FQ01_RESPONSABILIDADE_ENTULHO": 0,
    })
    assert [d.achado.regra_codigo for d in confirmed.achados_descartados] == ["R01"]


def test_conditional_followup_requires_compatibility_check_before_dismissing_power_entry() -> None:
    finding = AuditFinding(
        id="F-R18-FOLLOWUP", regra_codigo="R18", titulo="Padrão de entrada",
        descricao="Compatibilidade do padrão de entrada precisa ser confirmada.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta", evidencia_literal="Padrão existente sem comprovação de capacidade.",
    )
    engine = DiagnosticInterviewEngine()
    session = engine.prepare_interview("instalacoes.xlsx", [finding])
    initial_answers = {"Q05_PADRAO_ENTRADA_EXISTENTE": 1}
    followups = engine.build_follow_up_questions(session, initial_answers)
    assert [q.id for q in followups] == ["FQ02_PADRAO_COMPATIVEL"]

    session.perguntas.extend(followups)
    unverified = engine.apply_interview_answers(session, initial_answers)
    assert unverified.achados_descartados == []
    assert unverified.achados_finais[0].regra_codigo == "R18"

    verified = engine.apply_interview_answers(session, {
        **initial_answers,
        "FQ02_PADRAO_COMPATIVEL": 0,
    })
    assert [d.achado.regra_codigo for d in verified.achados_descartados] == ["R18"]


def test_reform_scope_followup_is_generated_only_when_reform_is_selected() -> None:
    engine = DiagnosticInterviewEngine()
    finding = AuditFinding(
        id="F-R07-SCOPE", regra_codigo="R07", titulo="Verga",
        descricao="Verificar necessidade de verga.",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="media", evidencia_literal="Vão sem elemento identificado.",
    )
    session = engine.prepare_interview("reforma.xlsx", [finding])
    questions = engine.build_follow_up_questions(session, {"Q01_TIPOLOGIA_OBRA": 2})
    assert [q.id for q in questions] == ["FQ03_ESCOPO_REFORMA"]
