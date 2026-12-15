"""Camada 1 (Ingestão Universal) e Passo 0 (Triagem Modo A vs. Modo B)."""

from __future__ import annotations

from pathlib import Path

from src.ingestion.doc_parser import parse_docx_document, parse_pdf_document
from src.ingestion.excel_parser import parse_csv_budget, parse_excel_workbook
from src.ingestion.models import (
    CellDateAnomaly,
    NormalizedBudgetItem,
    NormalizedDocumentSection,
    NormalizedRow,
    NormalizedSheet,
    NormalizedWorkbook,
    TriageResult,
)
from src.ingestion.triage import classify_triage


def ingest_document(path: Path | str, *, max_pdf_pages: int | None = None) -> NormalizedWorkbook:
    """Ponto de entrada único da Camada 1: ingere XLSX, CSV, PDF ou DOCX e aplica Triagem."""
    file_path = Path(path)
    ext = file_path.suffix.lower()

    if ext in {".xlsx", ".xlsm"}:
        wb = parse_excel_workbook(file_path)
    elif ext == ".csv":
        wb = parse_csv_budget(file_path)
    elif ext == ".pdf":
        wb = parse_pdf_document(file_path, max_pages=max_pdf_pages)
    elif ext == ".docx":
        wb = parse_docx_document(file_path)
    else:
        raise ValueError(f"Extensão de arquivo não suportada na Camada 1: '{ext}'. Use XLSX, CSV, PDF ou DOCX.")

    wb.triagem = classify_triage(wb)
    return wb


__all__ = [
    "CellDateAnomaly",
    "NormalizedBudgetItem",
    "NormalizedDocumentSection",
    "NormalizedRow",
    "NormalizedSheet",
    "NormalizedWorkbook",
    "TriageResult",
    "classify_triage",
    "ingest_document",
    "parse_csv_budget",
    "parse_docx_document",
    "parse_excel_workbook",
    "parse_pdf_document",
]
