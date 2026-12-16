"""Testes de integração do Sprint 5 — Exportadores HTML/XLSX e API Web FastAPI."""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

from src.web import app

client = TestClient(app)


def _build_sample_xlsx_bytes(bdi: float = 0.25, extra_value: float = 0.0) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ORÇAMENTO"
    ws.append(["Item", "Código", "Descrição", "Und", "Quant.", "Valor Unit s/ BDI", "Valor Unit c/ BDI", "Total c/ BDI"])
    ws.append(["1.1", "104658", "PISO PODOTATIL DE ALERTA", "M2", 10, 200.0, 200.0 * (1 + bdi), 2000.0 * (1 + bdi) + extra_value])
    ws.append(["1.2", None, "VIGA BALDRAME EM CONCRETO ARMADO", "M3", 8, 600.0, 600.0 * (1 + bdi), 4800.0 * (1 + bdi)])
    ws.append(["1.3", None, "REBOCO EXTERNO DE FACHADA", "M2", 100, 45.0, 45.0 * (1 + bdi), 4500.0 * (1 + bdi)])
    ws.append(["1.4", None, "QUADRO DE DISTRIBUICAO DIN PARA 12 DISJUNTORES", "UN", 1, 300.0, 300.0 * (1 + bdi), 300.0 * (1 + bdi)])

    ws_bdi = wb.create_sheet("BDI")
    ws_bdi.append(["BDI", bdi])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_web_index_and_health() -> None:
    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["status"] == "ok"

    r_idx = client.get("/")
    assert r_idx.status_code == 200
    assert "Entrevista Diagnóstica Adaptativa" in r_idx.text
    assert "Modo A" in r_idx.text and "Modo B" in r_idx.text


def test_full_web_audit_interview_and_html_xlsx_exports() -> None:
    xlsx_bytes = _build_sample_xlsx_bytes(bdi=0.25)

    # 1) Upload e execução das Camadas 1, 2 e 3 + preparo da Camada 3.5
    r_start = client.post(
        "/api/audit/start",
        files={"file": ("obra_teste.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        data={"uf": "PR", "regime": "sem_desoneracao", "modo_forcado": "AUTO"},
    )
    assert r_start.status_code == 200
    start_data = r_start.json()
    session_id = start_data["session_id"]
    assert start_data["triagem"]["modo"] == "MODO_A_ANALITICO"
    assert 3 <= len(start_data["entrevista"]["perguntas"]) <= 6

    # 2) Submissão da Entrevista Diagnóstica 1-clique (Camada 3.5)
    r_int = client.post(
        f"/api/audit/{session_id}/interview",
        json={
            "answers": {
                "Q01_TIPOLOGIA_OBRA": 0,  # Casa térrea -> descarta R12
                "Q05_PADRAO_ENTRADA_EXISTENTE": 1,  # Padrão já existe -> descarta R18
            }
        },
    )
    assert r_int.status_code == 200
    int_data = r_int.json()
    parecer = int_data["parecer_final"]
    assert parecer["falsos_positivos_evitados"] == 1  # Apenas R12; R18 aguarda validação condicional
    assert len(parecer["achados_por_grau_certeza"]) == 4

    # 3) Exportação do Relatório Executivo (HTML)
    r_html = client.get(int_data["export_urls"]["html"])
    assert r_html.status_code == 200
    assert "Relatório Executivo de Auditoria Orçamentária Residencial" in r_html.text
    assert "Perguntas Obrigatórias para Negociação Pré-Contrato" in r_html.text

    # 4) Exportação da Planilha XLSX (Human-in-the-Loop) com 5 abas
    r_xlsx = client.get(int_data["export_urls"]["xlsx"])
    assert r_xlsx.status_code == 200
    wb_out = openpyxl.load_workbook(io.BytesIO(r_xlsx.content))
    assert wb_out.sheetnames == [
        "1_Resumo_Executivo",
        "2_Achados_Human_in_the_Loop",
        "3_Curva_ABC_Corrigida",
        "4_Entrevista_Camada_3_5",
        "5_EAP_e_Equalizacao",
    ]
    assert wb_out["2_Achados_Human_in_the_Loop"].max_row >= 2


def test_web_equalize_endpoint_two_proposals() -> None:
    p1 = _build_sample_xlsx_bytes(bdi=0.25, extra_value=0.0)
    p2 = _build_sample_xlsx_bytes(bdi=0.30, extra_value=5000.0)

    r_eq = client.post(
        "/api/equalize",
        files=[
            ("files", ("proposta_1.xlsx", p1, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("proposta_2.xlsx", p2, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ],
    )
    assert r_eq.status_code == 200
    eq_data = r_eq.json()
    assert len(eq_data["propostas"]) == 2
    assert len(eq_data["ranking_equalizado"]) == 2


def test_stateless_vercel_flow() -> None:
    xlsx_bytes = _build_sample_xlsx_bytes(bdi=0.25)
    r_start = client.post(
        "/api/audit/start",
        files={"file": ("obra_vercel.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert r_start.status_code == 200
    payload = r_start.json()["stateless_payload"]

    r_int = client.post(
        "/api/audit/interview",
        json={"interview_session": payload["interview_session"], "answers": {"Q01_TIPOLOGIA_OBRA": 0}},
    )
    assert r_int.status_code == 200
    final_rep = r_int.json()["parecer_final"]

    r_html = client.post(
        "/api/audit/export/html",
        json={"workbook": payload["workbook"], "det_report": payload["det_report"], "final_report": final_rep},
    )
    assert r_html.status_code == 200
    assert "Relatório Executivo" in r_html.text

    r_xlsx = client.post(
        "/api/audit/export/xlsx",
        json={
            "workbook": payload["workbook"],
            "det_report": payload["det_report"],
            "final_report": final_rep,
            "eap_report": payload["eap_report"],
        },
    )
    assert r_xlsx.status_code == 200
    wb_out = openpyxl.load_workbook(io.BytesIO(r_xlsx.content))
    assert len(wb_out.sheetnames) == 5


def test_stateful_interview_rejects_incomplete_justification_with_422_and_exports_trail() -> None:
    xlsx_bytes = _build_sample_xlsx_bytes(bdi=0.25)
    r_start = client.post(
        "/api/audit/start",
        files={"file": ("obra_trilha.xlsx", xlsx_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert r_start.status_code == 200
    data = r_start.json()
    session_id = data["session_id"]
    ambs = data["entrevista"]["ambiguidades_contextuais"]
    assert ambs
    fid = ambs[0]["id"]

    # Justificativa ausente deve retornar 422 controlado (e não 500)
    r_bad = client.post(
        f"/api/audit/{session_id}/interview",
        json={"answers": {f"FINDING:{fid}": "nao_aplicavel"}},
    )
    assert r_bad.status_code == 422
    assert "justifique" in r_bad.json()["detail"].lower()

    # Com justificativa válida, a trilha deve aparecer no HTML e na aba 4 do XLSX
    justificativa = "Confirmado em vistoria técnica que o serviço não se aplica ao lote <teste>."
    r_ok = client.post(
        f"/api/audit/{session_id}/interview",
        json={
            "answers": {
                f"FINDING:{fid}": "nao_aplicavel",
                f"FINDING_REASON:{fid}": justificativa,
            }
        },
    )
    assert r_ok.status_code == 200

    r_html = client.get(f"/api/audit/{session_id}/export/html")
    assert r_html.status_code == 200
    assert "Trilha de Apontamentos Descartados" in r_html.text
    assert "&lt;teste&gt;" in r_html.text

    r_xlsx = client.get(f"/api/audit/{session_id}/export/xlsx")
    assert r_xlsx.status_code == 200
    wb_out = openpyxl.load_workbook(io.BytesIO(r_xlsx.content))
    ws4 = wb_out["4_Entrevista_Camada_3_5"]
    ws4_values = [cell for row in ws4.iter_rows(values_only=True) for cell in row if cell]
    assert any("Confirmado em vistoria técnica" in str(v) for v in ws4_values)


