"""Testes unitários do Sprint 4 — Equalização Multi-Proposta e Detector de Jogo de Planilha."""

from __future__ import annotations

import pytest

from src.engine import AuditFinding, CERTAINTY_LABELS, ProposalInput, equalize_proposals
from src.ingestion import NormalizedBudgetItem, NormalizedWorkbook


def _make_workbook(name: str, bdi: float, group_values: dict[str, float]) -> NormalizedWorkbook:
    """Cria um NormalizedWorkbook sintético com 1 item representativo por macroetapa informada."""
    templates = {
        "01": ("SERVICOS PRELIMINARES E CANTEIRO DE OBRA", "SERVICOS PRELIMINARES"),
        "02": ("ESCAVACAO E FUNDACOES EM SAPATAS E BALDRAME", "FUNDACOES"),
        "03": ("ESTRUTURA DE CONCRETO ARMADO E ALVENARIA", "ESTRUTURA E ALVENARIA"),
        "04": ("COBERTURA COM TELHA E IMPERMEABILIZACAO", "COBERTURA"),
        "05": ("INSTALACOES HIDROSSANITARIAS E ESGOTO", "HIDROSSANITARIAS"),
        "06": ("INSTALACOES ELETRICAS QDC E DISJUNTORES", "ELETRICAS"),
        "07": ("REVESTIMENTOS REBOCO CONTRAPISO E PORCELANATO", "REVESTIMENTOS E PISOS"),
        "08": ("ESQUADRIAS PORTAS JANELAS E VIDROS", "ESQUADRIAS"),
        "09": ("PINTURA INTERNA TETOS E FACHADA", "PINTURA"),
        "10": ("LIMPEZA FINAL POS-OBRA E ENTREGA", "LIMPEZA FINAL"),
    }
    itens: list[NormalizedBudgetItem] = []
    for code, val in group_values.items():
        if val <= 0:
            continue
        desc, grp = templates[code]
        itens.append(
            NormalizedBudgetItem(
                item_numero=f"{int(code)}.1",
                descricao=desc,
                unidade="VB",
                quantidade=1.0,
                preco_unitario_com_bdi=val,
                total_com_bdi=val,
                grupo_origem=grp,
            )
        )
    return NormalizedWorkbook(
        arquivo=f"{name}.xlsx",
        tipo_arquivo="xlsx",
        bdi_declarado_pct=bdi,
        itens=itens,
    )


def test_equalization_inverts_ranking_and_detects_jogo_de_planilha() -> None:
    # Proposta A: parece mais barata (R$ 250.000), mas omite Cobertura (04) e Elétricas (06)
    wb_a = _make_workbook(
        "proposta_a_incompleta",
        bdi=24.0,
        group_values={
            "01": 12000,
            "02": 26000,
            "03": 62000,
            "05": 42000,
            "07": 56000,
            "08": 26000,
            "09": 22000,
            "10": 4000,
        },
    )
    achados_a = [
        AuditFinding(
            id="F-001",
            regra_codigo="R04",
            titulo="Omissão de impermeabilização de baldrame",
            descricao="Risco estimado de aditivo.",
            grau_certeza="GC2_OMISSAO_PROVAVEL",
            grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
            severidade="critica",
            evidencia_literal="Ausência de impermeabilização",
            estimativa_risco_brl=12000.0,
        )
    ]

    # Proposta B: Construtora estruturada, completa nas 10 etapas (R$ 305.000), equilibrada
    wb_b = _make_workbook(
        "proposta_b_estruturada",
        bdi=25.0,
        group_values={
            "01": 14000,
            "02": 31000,
            "03": 74000,
            "04": 28000,
            "05": 28000,
            "06": 24000,
            "07": 55000,
            "08": 26000,
            "09": 21000,
            "10": 4000,
        },
    )

    # Proposta C: "Jogo de Planilha" (R$ 280.000) — etapas iniciais 01-03 infladas (~62%), acabamentos 07-10 esmagados (~15%)
    wb_c = _make_workbook(
        "proposta_c_jogo_planilha",
        bdi=22.0,
        group_values={
            "01": 30000,
            "02": 55000,
            "03": 90000,
            "04": 22000,
            "05": 22000,
            "06": 19000,
            "07": 20000,
            "08": 11000,
            "09": 9000,
            "10": 2000,
        },
    )
    achados_c = [
        AuditFinding(
            id="F-002",
            regra_codigo="DET-08",
            titulo="Sobrepreço em etapas iniciais",
            descricao="Risco financeiro de aditivo na fase de acabamento.",
            grau_certeza="GC3_DISTORCAO_COMERCIAL",
            grau_certeza_rotulo=CERTAINTY_LABELS["GC3_DISTORCAO_COMERCIAL"],
            severidade="alta",
            evidencia_literal="BDI efetivo divergente",
            estimativa_risco_brl=45000.0,
        )
    ]

    report = equalize_proposals(
        [
            ProposalInput(nome_proponente="Proposta A (Incompleta)", workbook=wb_a, achados=achados_a),
            ProposalInput(nome_proponente="Proposta B (Estruturada)", workbook=wb_b, achados=[]),
            ProposalInput(nome_proponente="Proposta C (Jogo de Planilha)", workbook=wb_c, achados=achados_c),
        ]
    )

    # Ranking aparente: A (250k) < C (280k) < B (305k)
    assert report.ranking_aparente == [
        "Proposta A (Incompleta)",
        "Proposta C (Jogo de Planilha)",
        "Proposta B (Estruturada)",
    ]

    # Ranking equalizado: B (305k) vence após equalização de lacunas e riscos!
    assert report.houve_inversao_ranking is True
    assert report.melhor_proposta_equalizada == "Proposta B (Estruturada)"
    assert report.ranking_equalizado[0] == "Proposta B (Estruturada)"

    # Verifica Jogo de Planilha detectado exclusivamente na Proposta C
    by_name = {p.nome_proponente: p for p in report.propostas}
    assert by_name["Proposta C (Jogo de Planilha)"].jogo_planilha.jogo_de_planilha_detectado is True
    assert by_name["Proposta C (Jogo de Planilha)"].jogo_planilha.nivel_conclusao == "sinal_preliminar"
    assert by_name["Proposta C (Jogo de Planilha)"].jogo_planilha.confirmacao_documental_necessaria is True
    assert "Não caracteriza" in by_name["Proposta C (Jogo de Planilha)"].jogo_planilha.alerta
    assert by_name["Proposta B (Estruturada)"].jogo_planilha.jogo_de_planilha_detectado is False
    assert len(report.alertas_jogo_planilha) == 1

    # Proposta A deve ter recebido lacunas equalizadas das etapas 04, 08 e 09
    assert by_name["Proposta A (Incompleta)"].lacunas_escopo_eap_brl > 0
    assert by_name["Proposta A (Incompleta)"].custo_real_equalizado_brl > by_name["Proposta B (Estruturada)"].custo_real_equalizado_brl


def test_equalizer_validates_proposal_count_bounds() -> None:
    wb = _make_workbook("unica", 25.0, {"01": 10000})
    with pytest.raises(ValueError, match="2 a 5 propostas"):
        equalize_proposals([ProposalInput(nome_proponente="Única", workbook=wb)])
    with pytest.raises(ValueError, match="2 a 5 propostas"):
        equalize_proposals([ProposalInput(nome_proponente=f"P{i}", workbook=wb) for i in range(6)])
