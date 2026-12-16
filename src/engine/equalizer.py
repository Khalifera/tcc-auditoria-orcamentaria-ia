"""Camada 4 — Equalização Multi-Proposta (EAP 10 grupos) e Detector de Jogo de Planilha.

Aceita de 2 a 5 propostas heterogêneas, normaliza todas na EAP residencial de
10 macroetapas, calcula o Custo Real Equalizado (Valor Aparente + Riscos/Omissões
+ Lacunas de Escopo frente à mediana das concorrentes) e calcula o Índice de
Desbalanceamento para flagrar "Jogo de Planilha" (frentes iniciais infladas e
acabamentos subprecificados).
"""

from __future__ import annotations

from statistics import median
import re
import unicodedata

from pydantic import BaseModel, Field

from src.engine.eap_classifier import EAPClassifier
from src.engine.models import AuditFinding
from src.ingestion.models import NormalizedWorkbook
from src.knowledge.loader import BaseLogicaServicos, load_base_logica


class ProposalInput(BaseModel):
    """Entrada de uma proposta concorrente para equalização."""

    nome_proponente: str
    workbook: NormalizedWorkbook
    achados: list[AuditFinding] = Field(default_factory=list)


class EqualizedEAPRow(BaseModel):
    codigo: str
    nome: str
    fase_macro: str
    valor_aparente_brl: float
    participacao_pct: float
    ajuste_lacuna_escopo_brl: float = 0.0
    valor_equalizado_brl: float


class JogoPlanilhaAnalysis(BaseModel):
    participacao_inicial_pct: float
    referencia_inicial_pct: float
    desvio_inicial_relativo_pct: float
    participacao_final_pct: float
    referencia_final_pct: float
    desvio_final_relativo_pct: float
    jogo_de_planilha_detectado: bool
    nivel_conclusao: str = "sem_sinal"
    metodologia: str = "Triagem por participação das macroetapas; não comprova jogo de planilha."
    confirmacao_documental_necessaria: bool = True
    alerta: str | None = None


class EqualizedProposal(BaseModel):
    nome_proponente: str
    arquivo: str
    bdi_declarado_pct: float | None = None
    valor_aparente_brl: float
    riscos_auditados_brl: float
    lacunas_escopo_eap_brl: float
    custo_real_equalizado_brl: float
    diferenca_aparente_vs_equalizado_pct: float
    qtd_achados: int = 0
    etapas_eap: list[EqualizedEAPRow] = Field(default_factory=list)
    jogo_planilha: JogoPlanilhaAnalysis


class EqualizationReport(BaseModel):
    propostas: list[EqualizedProposal]
    ranking_aparente: list[str]
    ranking_equalizado: list[str]
    houve_inversao_ranking: bool
    melhor_proposta_equalizada: str
    alertas_jogo_planilha: list[str] = Field(default_factory=list)
    recomendacao_tecnica: str


def _deduplicated_risk_total(findings: list[AuditFinding]) -> float:
    """Soma riscos uma única vez por ocorrência identificável, preservando o maior valor."""
    grouped: dict[tuple[str, ...], float] = {}
    for finding in findings:
        value = finding.estimativa_risco_brl
        if value is None or value <= 0:
            continue
        normalize = lambda text: " ".join(
            "".join(ch for ch in unicodedata.normalize("NFKD", text) if not unicodedata.combining(ch))
            .casefold().split()
        )
        # Uma mesma regra aplicada ao mesmo item pode aparecer em camadas
        # diferentes com títulos/evidências redigidos de forma distinta.
        # Canoniza o par item + regra e conserva o maior risco calculado.
        if finding.item_id:
            key = (
                "item",
                str(finding.item_id).strip().casefold(),
                normalize(finding.regra_codigo),
            )
        else:
            key = ("finding", normalize(finding.regra_codigo), normalize(finding.titulo))
        grouped[key] = max(grouped.get(key, 0.0), float(value))
    return round(sum(grouped.values()), 2)


class MultiProposalEqualizer:
    """Motor da Camada 4 para equalização de 2 a 5 propostas na EAP de 10 macroetapas."""

    def __init__(self, base_logica: BaseLogicaServicos | None = None) -> None:
        self.base_logica = base_logica or load_base_logica()
        self.eap_classifier = EAPClassifier(self.base_logica)

    def equalize(self, proposals: list[ProposalInput]) -> EqualizationReport:
        if not (2 <= len(proposals) <= 5):
            raise ValueError(f"A equalização aceita de 2 a 5 propostas concorrentes; recebido: {len(proposals)}.")

        eap_reports = [self.eap_classifier.classify_workbook(p.workbook) for p in proposals]

        # Calcula mediana por grupo EAP entre as propostas que efetivamente cotaram aquele grupo (> 0)
        group_medians: dict[str, float] = {}
        for g in self.base_logica.eap_residencial:
            vals = [
                rep.get_group(g.codigo).total_brl
                for rep in eap_reports
                if rep.get_group(g.codigo) is not None and rep.get_group(g.codigo).total_brl > 0
            ]
            group_medians[g.codigo] = round(median(vals), 2) if vals else 0.0

        # Referências SINAPI-PR (ponto médio das faixas típicas da base lógica) para fases inicial (01-03) e final (07-10)
        ref_inicial = sum(
            (g.peso_tipico_min_pct + g.peso_tipico_max_pct) / 2.0
            for g in self.base_logica.eap_residencial
            if g.fase_macro == "inicial"
        )
        ref_final = sum(
            (g.peso_tipico_min_pct + g.peso_tipico_max_pct) / 2.0
            for g in self.base_logica.eap_residencial
            if g.fase_macro == "final"
        )
        jp_cfg = self.base_logica.parametros_gerais.equalizacao_jogo_planilha

        # Referência comparativa: participação mediana das demais propostas,
        # não uma faixa normativa fixa tratada como prova de manipulação.
        phase_shares: dict[str, tuple[float, float, int, int]] = {}
        for idx, report in enumerate(eap_reports):
            initial = sum(g.participacao_pct for g in report.resumo_grupos if g.fase_macro == "inicial")
            final = sum(g.participacao_pct for g in report.resumo_grupos if g.fase_macro == "final")
            initial_count = sum(1 for g in report.resumo_grupos if g.fase_macro == "inicial" and g.total_brl > 0)
            final_count = sum(1 for g in report.resumo_grupos if g.fase_macro == "final" and g.total_brl > 0)
            phase_shares[str(idx)] = (initial, final, initial_count, final_count)

        equalized_list: list[EqualizedProposal] = []
        jp_alerts: list[str] = []

        for proposal_index, (prop, eap_rep) in enumerate(zip(proposals, eap_reports)):
            valor_aparente = round(eap_rep.total_geral_brl, 2)
            riscos_auditados = _deduplicated_risk_total(prop.achados)

            etapas_rows: list[EqualizedEAPRow] = []
            lacunas_total = 0.0
            part_inicial = 0.0
            part_final = 0.0

            for g_summary in eap_rep.resumo_grupos:
                if g_summary.fase_macro == "inicial":
                    part_inicial += g_summary.participacao_pct
                elif g_summary.fase_macro == "final":
                    part_final += g_summary.participacao_pct

                # Se a proposta omitiu totalmente uma etapa cotada pelas concorrentes, equaliza pela mediana
                ajuste_lacuna = 0.0
                if g_summary.total_brl == 0.0 and group_medians[g_summary.codigo] > 0.0:
                    ajuste_lacuna = group_medians[g_summary.codigo]
                    lacunas_total += ajuste_lacuna

                etapas_rows.append(
                    EqualizedEAPRow(
                        codigo=g_summary.codigo,
                        nome=g_summary.nome,
                        fase_macro=g_summary.fase_macro,
                        valor_aparente_brl=g_summary.total_brl,
                        participacao_pct=g_summary.participacao_pct,
                        ajuste_lacuna_escopo_brl=round(ajuste_lacuna, 2),
                        valor_equalizado_brl=round(g_summary.total_brl + ajuste_lacuna, 2),
                    )
                )

            lacunas_total = round(lacunas_total, 2)
            custo_real = round(valor_aparente + riscos_auditados + lacunas_total, 2)
            diff_pct = round(((custo_real - valor_aparente) / valor_aparente) * 100.0, 2) if valor_aparente > 0 else 0.0

            peers = [v for idx, v in phase_shares.items() if int(idx) != proposal_index]
            peer_initial = median([v[0] for v in peers]) if peers else ref_inicial
            peer_final = median([v[1] for v in peers]) if peers else ref_final
            desvio_ini = round(((part_inicial - peer_initial) / peer_initial) * 100.0, 2) if peer_initial > 0 else 0.0
            desvio_fim = round(((part_final - peer_final) / peer_final) * 100.0, 2) if peer_final > 0 else 0.0
            initial_coverage = phase_shares[str(proposal_index)][2]
            final_coverage = phase_shares[str(proposal_index)][3]

            # O indicador exige distorção simultânea nas duas pontas e cobertura
            # mínima de etapas. Continua sendo triagem: não há prova sem preços
            # unitários, quantitativos contratuais, medições e aditivos.
            is_jp = (
                initial_coverage >= 2
                and final_coverage >= 2
                and desvio_ini > jp_cfg.desvio_etapas_iniciais_alerta_pct
                and desvio_fim < -abs(jp_cfg.desvio_etapas_finais_alerta_pct)
            )
            alerta_jp: str | None = None
            if is_jp:
                alerta_jp = (
                    f"SINAL PRELIMINAR DE DESBALANCEAMENTO ({prop.nome_proponente}): etapas iniciais (01–03) "
                    f"representam {part_inicial:.1f}% ({desvio_ini:+.1f}% vs. mediana das concorrentes "
                    f"{peer_initial:.1f}%) e etapas finais (07–10) {part_final:.1f}% "
                    f"({desvio_fim:+.1f}% vs. mediana {peer_final:.1f}%). "
                    "Não caracteriza, isoladamente, jogo de planilha. Conferir preços unitários, "
                    "quantitativos contratuais, cronograma físico-financeiro, medições e aditivos."
                )
                jp_alerts.append(alerta_jp)

            equalized_list.append(
                EqualizedProposal(
                    nome_proponente=prop.nome_proponente,
                    arquivo=prop.workbook.arquivo,
                    bdi_declarado_pct=prop.workbook.bdi_declarado_pct,
                    valor_aparente_brl=valor_aparente,
                    riscos_auditados_brl=riscos_auditados,
                    lacunas_escopo_eap_brl=lacunas_total,
                    custo_real_equalizado_brl=custo_real,
                    diferenca_aparente_vs_equalizado_pct=diff_pct,
                    qtd_achados=len(prop.achados),
                    etapas_eap=etapas_rows,
                    jogo_planilha=JogoPlanilhaAnalysis(
                        participacao_inicial_pct=round(part_inicial, 2),
                        referencia_inicial_pct=round(peer_initial, 2),
                        desvio_inicial_relativo_pct=desvio_ini,
                        participacao_final_pct=round(part_final, 2),
                        referencia_final_pct=round(peer_final, 2),
                        desvio_final_relativo_pct=desvio_fim,
                        jogo_de_planilha_detectado=is_jp,
                        nivel_conclusao="sinal_preliminar" if is_jp else "sem_sinal",
                        metodologia=(
                            "Comparação bilateral da participação das fases iniciais e finais com a mediana das demais propostas; "
                            "exige ao menos duas macroetapas cotadas em cada fase. Indicador de triagem, não prova de manipulação."
                        ),
                        confirmacao_documental_necessaria=True,
                        alerta=alerta_jp,
                    ),
                )
            )

        ranking_aparente = [p.nome_proponente for p in sorted(equalized_list, key=lambda x: x.valor_aparente_brl)]
        ranking_equalizado = [
            p.nome_proponente for p in sorted(equalized_list, key=lambda x: x.custo_real_equalizado_brl)
        ]
        inversao = ranking_aparente[0] != ranking_equalizado[0]
        vencedora = ranking_equalizado[0]
        vencedora_obj = next(p for p in equalized_list if p.nome_proponente == vencedora)

        if inversao:
            recomendacao = (
                f"Houve inversão do ranking estimado após ajustes de riscos e lacunas presumidas: '{ranking_aparente[0]}' tinha o menor preço aparente, "
                f"porém '{vencedora}' apresenta o menor Custo Real Equalizado (R$ {vencedora_obj.custo_real_equalizado_brl:,.2f}), "
                f"com maior previsibilidade contratual."
            )
        else:
            recomendacao = (
                f"'{vencedora}' apresenta o menor custo estimado após os ajustes parametrizados (R$ {vencedora_obj.custo_real_equalizado_brl:,.2f}). "
                "A classificação depende da validação das lacunas de escopo e dos riscos antes da contratação."
            )

        return EqualizationReport(
            propostas=equalized_list,
            ranking_aparente=ranking_aparente,
            ranking_equalizado=ranking_equalizado,
            houve_inversao_ranking=inversao,
            melhor_proposta_equalizada=vencedora,
            alertas_jogo_planilha=jp_alerts,
            recomendacao_tecnica=recomendacao,
        )


def equalize_proposals(proposals: list[ProposalInput]) -> EqualizationReport:
    """Atalho funcional para equalizar de 2 a 5 propostas na EAP de 10 macroetapas."""
    return MultiProposalEqualizer().equalize(proposals)
