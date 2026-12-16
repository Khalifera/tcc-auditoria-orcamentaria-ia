from __future__ import annotations

import io

import openpyxl
from fastapi.testclient import TestClient

from src.engine.eap_classifier import EAPClassifier
from src.engine.equalizer import _deduplicated_risk_total
from src.engine.models import AuditFinding, CERTAINTY_LABELS
from src.ingestion import NormalizedBudgetItem
from src.web.app import app

client = TestClient(app)


def _finding(*, finding_id: str, title: str, evidence: str, amount: float) -> AuditFinding:
    return AuditFinding(
        id=finding_id,
        regra_codigo="R04",
        titulo=title,
        descricao="Achado de teste",
        grau_certeza="GC2_OMISSAO_PROVAVEL",
        grau_certeza_rotulo=CERTAINTY_LABELS["GC2_OMISSAO_PROVAVEL"],
        severidade="alta",
        evidencia_literal=evidence,
        estimativa_risco_brl=amount,
    )


def test_duplicate_financial_findings_are_not_summed_twice() -> None:
    findings = [
        _finding(finding_id="F-1", title="Impermeabilização ausente", evidence="Sem impermeabilização", amount=12000),
        _finding(finding_id="F-2", title="Impermeabilização ausente", evidence="Sem impermeabilização", amount=9000),
        _finding(finding_id="F-3", title="Pintura não prevista", evidence="Sem pintura", amount=3000),
    ]
    assert _deduplicated_risk_total(findings) == 15000


def test_unknown_eap_item_is_not_forced_into_first_group() -> None:
    item = NormalizedBudgetItem(descricao="QZXV-91827 UNIDADE EXOTICA SEM MATCH")
    classified = EAPClassifier().classify_item(item)
    assert classified.status_classificacao == "nao_classificado"
    assert classified.eap_codigo is None
    assert classified.eap_nome is None

def test_local_site_administration_is_classified_as_preliminaries() -> None:
    item = NormalizedBudgetItem(descricao="ADMINISTRAÇÃO LOCAL - ENGENHEIRO RESIDENTE E MESTRE DE OBRAS")
    classified = EAPClassifier().classify_item(item)
    assert classified.status_classificacao == "classificado"
    assert classified.eap_codigo == "01"



def test_upload_rejects_disallowed_extension_and_oversized_file() -> None:
    disallowed = client.post(
        "/api/audit/start",
        files={"file": ("payload.exe", b"MZ" + b"x" * 32, "application/octet-stream")},
    )
    assert disallowed.status_code == 400

    oversized = client.post(
        "/api/audit/start",
        files={"file": ("large.csv", b"a" * (20 * 1024 * 1024 + 1), "text/csv")},
    )
    assert oversized.status_code == 400
    assert "limite" in oversized.json()["detail"].lower()


def test_upload_rejects_fake_pdf_and_fake_xlsx() -> None:
    fake_pdf = client.post(
        "/api/audit/start",
        files={"file": ("fake.pdf", b"not a pdf", "application/pdf")},
    )
    assert fake_pdf.status_code == 400

    fake_xlsx = client.post(
        "/api/audit/start",
        files={"file": ("fake.xlsx", b"not a zip archive", "application/octet-stream")},
    )
    assert fake_xlsx.status_code == 400


def test_frontend_does_not_interpolate_uploaded_content_as_html() -> None:
    from pathlib import Path

    html = (Path(__file__).parents[1] / "src" / "web" / "static" / "index.html").read_text(encoding="utf-8")
    assert ".innerHTML" not in html
    assert "textContent" in html
    assert "createElement" in html
