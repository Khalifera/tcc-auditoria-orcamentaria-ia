"""Camada 4 — Exportadores de Relatório Executivo (HTML/PDF-ready) e Planilha XLSX (Human-in-the-Loop)."""

from __future__ import annotations

import html
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from src.engine.diagnostic_interview import FinalAuditReport
from src.engine.eap_classifier import EAPClassificationReport
from src.engine.equalizer import EqualizationReport
from src.engine.models import CERTAINTY_LABELS, DeterministicAuditReport
from src.ingestion.models import NormalizedWorkbook


def _fmt_brl(value: float | None) -> str:
    if value is None:
        return "—"
    formatted = f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {formatted}"


def export_executive_html(
    workbook: NormalizedWorkbook,
    det_report: DeterministicAuditReport,
    final_report: FinalAuditReport,
    *,
    equalization: EqualizationReport | None = None,
) -> str:
    """Gera Relatório Executivo autocontido em HTML (pronto para impressão em PDF)."""
    valor_aparente = det_report.total_com_bdi_recalculado or det_report.total_sem_bdi_recalculado
    risco_total = final_report.risco_total_estimado_brl
    custo_estimado = valor_aparente + risco_total

    sections_html: list[str] = []
    for label in CERTAINTY_LABELS.values():
        items = final_report.achados_por_grau_certeza.get(label, [])
        if not items:
            continue
        rows = []
        for f in items:
            sev_class = f"sev-{f.severidade}"
            rows.append(
                f"<tr>"
                f"<td><span class='badge {sev_class}'>{html.escape(f.severidade.upper())}</span></td>"
                f"<td><code>{html.escape(f.regra_codigo)}</code></td>"
                f"<td><strong>{html.escape(f.titulo)}</strong><br><small>{html.escape(f.descricao)}</small></td>"
                f"<td><small>{html.escape(f.evidencia_literal)}</small></td>"
                f"<td class='num'>{html.escape(_fmt_brl(f.estimativa_risco_brl))}</td>"
                f"</tr>"
            )
        sections_html.append(
            f"<section class='card'>"
            f"<h2>{html.escape(label)} ({len(items)})</h2>"
            f"<table><thead><tr><th>Sev.</th><th>Regra</th><th>Achado</th><th>Evidência Literal</th><th>Risco Est.</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
            f"</section>"
        )

    negotiation_qs = [
        f"<li><strong>[{html.escape(f.regra_codigo)}]</strong> {html.escape(f.pergunta_negociacao)}</li>"
        for f in final_report.achados_finais
        if f.pergunta_negociacao
    ]

    eq_html = ""
    if equalization is not None:
        eq_rows = []
        for p in equalization.propostas:
            jp_badge = "<span class='badge sev-critica'>JOGO DE PLANILHA</span>" if p.jogo_planilha.jogo_de_planilha_detectado else "<span class='badge sev-baixa'>Equilibrada</span>"
            eq_rows.append(
                f"<tr>"
                f"<td><strong>{html.escape(p.nome_proponente)}</strong></td>"
                f"<td class='num'>{html.escape(_fmt_brl(p.valor_aparente_brl))}</td>"
                f"<td class='num'>{html.escape(_fmt_brl(p.riscos_auditados_brl + p.lacunas_escopo_eap_brl))}</td>"
                f"<td class='num'><strong>{html.escape(_fmt_brl(p.custo_real_equalizado_brl))}</strong></td>"
                f"<td>{jp_badge}</td>"
                f"</tr>"
            )
        eq_html = (
            f"<section class='card'>"
            f"<h2>Equalização Multi-Proposta (EAP 10 Macroetapas)</h2>"
            f"<p>{html.escape(equalization.recomendacao_tecnica)}</p>"
            f"<table><thead><tr><th>Proponente</th><th>Valor Aparente</th><th>Riscos + Lacunas</th><th>Custo Real Equalizado</th><th>Equilíbrio</th></tr></thead>"
            f"<tbody>{''.join(eq_rows)}</tbody></table>"
            f"</section>"
        )

    dismissed_html = ""
    if final_report.achados_descartados:
        d_rows = []
        for d in final_report.achados_descartados:
            just_txt = html.escape(d.justificativa_usuario) if d.justificativa_usuario else "—"
            d_rows.append(
                f"<tr>"
                f"<td><code>{html.escape(d.achado.regra_codigo)}</code></td>"
                f"<td><strong>{html.escape(d.achado.titulo)}</strong></td>"
                f"<td>{html.escape(d.motivo_descarte)}</td>"
                f"<td>{just_txt}</td>"
                f"</tr>"
            )
        dismissed_html = (
            f"<section class='card'>"
            f"<h2>Trilha de Apontamentos Descartados (Camada 3.5 — {len(final_report.achados_descartados)})</h2>"
            f"<table><thead><tr><th>Regra</th><th>Apontamento</th><th>Motivo do Descarte</th><th>Justificativa do Usuário</th></tr></thead>"
            f"<tbody>{''.join(d_rows)}</tbody></table>"
            f"</section>"
        )

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8" />
<title>Relatório Executivo de Auditoria — {html.escape(workbook.arquivo)}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 28px; }}
  .container {{ max-width: 1080px; margin: 0 auto; }}
  header {{ background: #0f172a; color: #f8fafc; padding: 24px 28px; border-radius: 12px; margin-bottom: 20px; }}
  header h1 {{ margin: 0 0 6px 0; font-size: 22px; }}
  header p {{ margin: 0; color: #cbd5e1; font-size: 13px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 20px; }}
  .kpi {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px; }}
  .kpi .label {{ font-size: 12px; color: #64748b; text-transform: uppercase; letter-spacing: .04em; }}
  .kpi .value {{ font-size: 20px; font-weight: 700; margin-top: 6px; color: #0f172a; }}
  .card {{ background: #fff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 20px; margin-bottom: 18px; }}
  .card h2 {{ margin: 0 0 12px 0; font-size: 17px; color: #0f172a; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ border-bottom: 1px solid #e2e8f0; padding: 9px 10px; text-align: left; vertical-align: top; }}
  th {{ background: #f1f5f9; color: #334155; font-weight: 600; }}
  td.num {{ text-align: right; white-space: nowrap; }}
  .badge {{ display: inline-block; padding: 3px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }}
  .sev-critica {{ background: #fee2e2; color: #991b1b; }}
  .sev-alta {{ background: #ffedd5; color: #9a3412; }}
  .sev-media {{ background: #fef9c3; color: #854d0e; }}
  .sev-baixa {{ background: #dcfce7; color: #166534; }}
  ol {{ padding-left: 20px; line-height: 1.6; font-size: 14px; }}
  @media print {{ body {{ background: #fff; padding: 0; }} .card, .kpi {{ break-inside: avoid; }} }}
</style>
</head>
<body>
<div class="container">
  <header>
    <h1>Relatório Executivo de Auditoria Orçamentária Residencial</h1>
    <p>Arquivo: {html.escape(workbook.arquivo)} • Modo: {html.escape(det_report.modo_triagem or 'N/A')} • Referência: SINAPI-{html.escape(det_report.uf_referencia)} (03/2026)</p>
  </header>
  <div class="kpis">
    <div class="kpi"><div class="label">Valor Aparente</div><div class="value">{html.escape(_fmt_brl(valor_aparente))}</div></div>
    <div class="kpi"><div class="label">Riscos / Desvios Est.</div><div class="value">{html.escape(_fmt_brl(risco_total))}</div></div>
    <div class="kpi"><div class="label">Custo Real Estimado</div><div class="value">{html.escape(_fmt_brl(custo_estimado))}</div></div>
    <div class="kpi"><div class="label">Falsos Positivos Evitados</div><div class="value">{final_report.falsos_positivos_evitados}</div></div>
  </div>
  {eq_html}
  {''.join(sections_html) or '<section class="card"><p>Nenhum apontamento ativo após a Entrevista Diagnóstica.</p></section>'}
  {dismissed_html}
  <section class="card">
    <h2>Perguntas Obrigatórias para Negociação Pré-Contrato ({len(negotiation_qs)})</h2>
    <ol>{''.join(negotiation_qs) or '<li>Nenhuma pendência de negociação identificada.</li>'}</ol>
  </section>
</div>
</body>
</html>
"""


def export_audit_xlsx(
    dest_path: Path | str,
    workbook: NormalizedWorkbook,
    det_report: DeterministicAuditReport,
    final_report: FinalAuditReport,
    eap_report: EAPClassificationReport,
    *,
    equalization: EqualizationReport | None = None,
) -> Path:
    """Exporta planilha XLSX de auditoria com Ficha Human-in-the-Loop, Curva ABC e EAP."""
    out_path = Path(dest_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    def _style_header(ws, row_idx: int = 1) -> None:
        for cell in ws[row_idx]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Aba 1: Resumo Executivo
    ws1 = wb.active
    ws1.title = "1_Resumo_Executivo"
    ws1.append(["Indicador", "Valor"])
    _style_header(ws1)
    ws1.append(["Arquivo Auditado", workbook.arquivo])
    ws1.append(["Modo de Triagem", det_report.modo_triagem or "N/A"])
    ws1.append(["Referência SINAPI", f"{det_report.uf_referencia} ({det_report.regime_referencia})"])
    ws1.append(["Total de Itens Analisados", det_report.total_itens_analisados])
    ws1.append(["Total sem BDI Recalculado (R$)", det_report.total_sem_bdi_recalculado])
    ws1.append(["Total com BDI Recalculado (R$)", det_report.total_com_bdi_recalculado])
    ws1.append(["BDI Declarado (%)", det_report.bdi_declarado_pct])
    ws1.append(["BDI Efetivo Global (%)", det_report.bdi_efetivo_global_pct])
    ws1.append(["Achados Ativos Pós-Entrevista", len(final_report.achados_finais)])
    ws1.append(["Falsos Positivos Evitados (Camada 3.5)", final_report.falsos_positivos_evitados])
    ws1.append(["Risco Financeiro Estimado (R$)", final_report.risco_total_estimado_brl])
    ws1.column_dimensions["A"].width = 42
    ws1.column_dimensions["B"].width = 34

    # Aba 2: Ficha de Validação Humana (Human-in-the-Loop)
    ws2 = wb.create_sheet("2_Achados_Human_in_the_Loop")
    ws2.append(
        [
            "ID",
            "Grau de Certeza",
            "Severidade",
            "Regra",
            "Camada",
            "Item / Aba-Célula",
            "Título",
            "Evidência Literal",
            "Risco Est. (R$)",
            "Pergunta de Negociação",
            "Validação Engenheiro (VP/FP)",
            "Observações RT",
        ]
    )
    _style_header(ws2)
    for f in final_report.achados_finais:
        loc = " | ".join(x for x in (f.item_id, f.aba_celula) if x)
        ws2.append(
            [
                f.id,
                f.grau_certeza_rotulo,
                f.severidade.upper(),
                f.regra_codigo,
                f.camada_origem,
                loc,
                f.titulo,
                f.evidencia_literal,
                f.estimativa_risco_brl,
                f.pergunta_negociacao or "",
                "",
                "",
            ]
        )
    for col, width in zip("ABCDEFGHIJKL", [10, 34, 12, 14, 24, 22, 38, 46, 16, 46, 24, 28]):
        ws2.column_dimensions[col].width = width

    # Aba 3: Curva ABC Corrigida
    ws3 = wb.create_sheet("3_Curva_ABC_Corrigida")
    ws3.append(["Ordem", "Item", "Código", "Descrição", "Valor Total (R$)", "Participação (%)", "Acumulado (%)", "Faixa"])
    _style_header(ws3)
    for item in det_report.curva_abc.itens:
        ws3.append(
            [
                item.ordem,
                item.item_numero or "",
                item.codigo or "",
                item.descricao,
                item.valor_total,
                item.participacao_pct,
                item.acumulado_pct,
                item.faixa,
            ]
        )
    for col, width in zip("ABCDEFGH", [10, 10, 12, 50, 18, 16, 16, 10]):
        ws3.column_dimensions[col].width = width

    # Aba 4: Entrevista Diagnóstica (Camada 3.5)
    ws4 = wb.create_sheet("4_Entrevista_Camada_3_5")
    ws4.append(["Pergunta ID", "Resposta do Usuário"])
    _style_header(ws4)
    for q_id, ans in final_report.respostas_entrevista.items():
        ws4.append([q_id, ans])
    ws4.append([])
    ws4.append(["Achado Descartado (Regra)", "Título", "Motivo do Descarte (Camada 3.5)", "Justificativa do Usuário"])
    _style_header(ws4, row_idx=ws4.max_row)
    for d in final_report.achados_descartados:
        ws4.append([d.achado.regra_codigo, d.achado.titulo, d.motivo_descarte, d.justificativa_usuario or ""])
    ws4.column_dimensions["A"].width = 34
    ws4.column_dimensions["B"].width = 48
    ws4.column_dimensions["C"].width = 54
    ws4.column_dimensions["D"].width = 54

    # Aba 5: EAP 10 Macroetapas e Equalização
    ws5 = wb.create_sheet("5_EAP_e_Equalizacao")
    ws5.append(["Código EAP", "Macroetapa", "Fase", "Qtd Itens", "Total (R$)", "Participação (%)"])
    _style_header(ws5)
    for g in eap_report.resumo_grupos:
        ws5.append([g.codigo, g.nome, g.fase_macro, g.qtd_itens, g.total_brl, g.participacao_pct])
    ws5.append([])
    ws5.append([
        "Itens sem classificação automática",
        eap_report.qtd_itens_nao_classificados,
        "Valor (R$)",
        eap_report.valor_nao_classificado_brl,
    ])
    ws5.append(["Item", "Código", "Descrição", "Valor (R$)", "Status", "Palavra-chave"])
    _style_header(ws5, row_idx=ws5.max_row)
    for item in eap_report.itens_classificados:
        if item.status_classificacao != "classificado":
            ws5.append([
                item.item_numero or "",
                item.codigo or "",
                item.descricao,
                item.valor_brl,
                item.status_classificacao,
                item.palavra_chave_match or "",
            ])

    if equalization is not None:
        ws5.append([])
        ws5.append(
            [
                "Proponente",
                "Valor Aparente (R$)",
                "Riscos Auditados (R$)",
                "Lacunas EAP (R$)",
                "Custo Real Equalizado (R$)",
                "Jogo de Planilha?",
            ]
        )
        _style_header(ws5, row_idx=ws5.max_row)
        for p in equalization.propostas:
            ws5.append(
                [
                    p.nome_proponente,
                    p.valor_aparente_brl,
                    p.riscos_auditados_brl,
                    p.lacunas_escopo_eap_brl,
                    p.custo_real_equalizado_brl,
                    "SIM — ALERTA CRÍTICO" if p.jogo_planilha.jogo_de_planilha_detectado else "NÃO",
                ]
            )
    for col, width in zip("ABCDEF", [26, 36, 18, 18, 24, 24]):
        ws5.column_dimensions[col].width = width

    wb.save(out_path)
    return out_path
