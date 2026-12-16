"""Sprint 5 — Backend FastAPI da Ferramenta de Auditoria Orçamentária Residencial.

Orquestra Camadas 1, 2, 3, 3.5 e 4 via endpoints REST e serve o dashboard web
dark-mode em `/` com entrevista diagnóstica 1-clique e exportação HTML/XLSX.
"""

from __future__ import annotations

import csv
import tempfile
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, Response
from pydantic import BaseModel

from src.engine import (
    DeterministicAuditReport,
    DeterministicAuditor,
    DiagnosticInterviewEngine,
    EAPClassificationReport,
    FinalAuditReport,
    InterviewSession,
    ProposalInput,
    SemanticAuditor,
    equalize_proposals,
)
from src.ingestion import NormalizedWorkbook, ingest_document
from src.knowledge.loader import SinapiRegime
from src.reporting import export_audit_xlsx, export_executive_html

STATIC_DIR = Path(__file__).resolve().parent / "static"

MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAX_EQUALIZATION_TOTAL_BYTES = 50 * 1024 * 1024
UPLOAD_CHUNK_BYTES = 1024 * 1024
ALLOWED_BUDGET_EXTENSIONS = {".xlsx", ".xlsm", ".csv", ".pdf", ".docx"}
ALLOWED_MEMORIAL_EXTENSIONS = {".pdf", ".docx"}


def _validate_uploaded_file(path: Path, extension: str) -> None:
    """Valida assinatura e estrutura básica; não confia no MIME informado pelo navegador."""
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError("O arquivo enviado está vazio ou não pôde ser lido.")

    try:
        if extension in {".xlsx", ".xlsm", ".docx"}:
            if not zipfile.is_zipfile(path):
                raise ValueError("O arquivo não é um contêiner Office válido.")
            with zipfile.ZipFile(path) as archive:
                names = set(archive.namelist())
                total_uncompressed = sum(info.file_size for info in archive.infolist())
                if len(names) > 10_000 or total_uncompressed > 100 * 1024 * 1024:
                    raise ValueError("O arquivo Office excede os limites internos de processamento.")
                if extension in {".xlsx", ".xlsm"} and not {
                    "[Content_Types].xml", "xl/workbook.xml"
                }.issubset(names):
                    raise ValueError("O arquivo não contém uma estrutura XLSX/XLSM válida.")
                if extension == ".docx" and not {
                    "[Content_Types].xml", "word/document.xml"
                }.issubset(names):
                    raise ValueError("O arquivo não contém uma estrutura DOCX válida.")
        elif extension == ".pdf":
            with path.open("rb") as stream:
                if not stream.read(1024).lstrip().startswith(b"%PDF-"):
                    raise ValueError("O arquivo não possui assinatura PDF válida.")
        elif extension == ".csv":
            raw = path.read_bytes()
            if b"\x00" in raw:
                raise ValueError("O CSV contém bytes nulos e parece ser um arquivo binário.")
            try:
                text = raw.decode("utf-8-sig")
            except UnicodeDecodeError as exc:
                raise ValueError("O CSV deve estar codificado em UTF-8.") from exc
            if not any(row for row in csv.reader(text.splitlines())):
                raise ValueError("O CSV não contém dados.")
        else:
            raise ValueError("Formato de arquivo não permitido.")
    except zipfile.BadZipFile as exc:
        raise ValueError("O arquivo Office está corrompido.") from exc


async def _save_upload_temp(
    upload: UploadFile,
    target_dir: Path,
    *,
    allowed_extensions: set[str] = ALLOWED_BUDGET_EXTENSIONS,
    max_bytes: int = MAX_UPLOAD_BYTES,
) -> Path:
    """Salva upload em nome aleatório, limitado por tamanho e validado pelo conteúdo."""
    original_name = Path(upload.filename or "").name
    extension = Path(original_name).suffix.lower()
    if extension not in allowed_extensions:
        raise ValueError(
            f"Formato '{extension or 'sem extensão'}' não permitido. "
            f"Formatos aceitos: {', '.join(sorted(allowed_extensions))}."
        )

    dest = target_dir / f"{uuid.uuid4().hex}{extension}"
    total = 0
    try:
        with dest.open("wb") as output:
            while chunk := await upload.read(UPLOAD_CHUNK_BYTES):
                total += len(chunk)
                if total > max_bytes:
                    raise ValueError(
                        f"Arquivo excede o limite de {max_bytes // (1024 * 1024)} MB."
                    )
                output.write(chunk)
        _validate_uploaded_file(dest, extension)
        return dest
    except Exception:
        dest.unlink(missing_ok=True)
        raise

app = FastAPI(
    title="Auditoria Orçamentária Residencial — SINAPI-PR",
    version="0.5.0",
    description="Protocolo Híbrido de Auditoria Pré-Contrato e Equalização de Propostas (TCC Engenharia Civil — UTFPR).",
)


@dataclass
class _AuditSessionState:
    workbook: NormalizedWorkbook
    det_report: DeterministicAuditReport
    eap_report: EAPClassificationReport
    interview_session: InterviewSession
    final_report: FinalAuditReport | None = None


_SESSIONS: dict[str, _AuditSessionState] = {}


class InterviewAnswersPayload(BaseModel):
    answers: dict[str, str | int]


class StatelessInterviewPayload(BaseModel):
    interview_session: InterviewSession
    answers: dict[str, str | int]


class InterviewFollowupsPayload(BaseModel):
    interview_session: InterviewSession
    answers: dict[str, str | int]


class StatelessExportHtmlPayload(BaseModel):
    workbook: NormalizedWorkbook
    det_report: DeterministicAuditReport
    final_report: FinalAuditReport


class StatelessExportXlsxPayload(BaseModel):
    workbook: NormalizedWorkbook
    det_report: DeterministicAuditReport
    final_report: FinalAuditReport
    eap_report: EAPClassificationReport


@app.get("/", response_class=HTMLResponse)
def index_page() -> HTMLResponse:
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(status_code=404, detail="Interface web não encontrada.")
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok", "referencia": "SINAPI-PR 03/2026"}


@app.post("/api/audit/start")
async def start_audit(
    file: UploadFile = File(...),
    memorial: UploadFile | None = File(default=None),
    uf: str = Form(default="PR"),
    regime: SinapiRegime = Form(default="sem_desoneracao"),
    modo_forcado: str = Form(default="AUTO"),
    has_complementary_projects: bool = Form(default=False),
) -> dict:
    """Executa Camadas 1, 2 e 3 e prepara a Entrevista Diagnóstica (Camada 3.5)."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        try:
            budget_path = await _save_upload_temp(file, tmp_dir)
            wb = ingest_document(budget_path)
            # Preserva o nome original seguro no relatório, sem caminho local ou diretórios enviados.
            wb.arquivo = Path(file.filename or budget_path.name).name

            memorial_wb: NormalizedWorkbook | None = None
            if memorial is not None and memorial.filename:
                mem_path = await _save_upload_temp(
                    memorial, tmp_dir, allowed_extensions=ALLOWED_MEMORIAL_EXTENSIONS
                )
                memorial_wb = ingest_document(mem_path)
        except (ValueError, zipfile.BadZipFile, OSError) as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            raise HTTPException(
                status_code=400,
                detail="O arquivo é inválido ou não pôde ser processado. Verifique o formato e tente novamente.",
            ) from exc

    if modo_forcado in {"MODO_A_ANALITICO", "MODO_B_SIMPLIFICADO"} and wb.triagem is not None:
        wb.triagem.modo = modo_forcado  # type: ignore[assignment]

    det_report = DeterministicAuditor(uf=uf, regime=regime).audit(wb)
    sem_report = SemanticAuditor().audit(wb, deterministic_report=det_report, memorial=memorial_wb)

    all_findings = det_report.achados + sem_report.achados
    interview_engine = DiagnosticInterviewEngine()
    session = interview_engine.prepare_interview(
        wb.arquivo,
        all_findings,
        has_complementary_projects=has_complementary_projects,
    )

    session_id = uuid.uuid4().hex[:12]
    _SESSIONS[session_id] = _AuditSessionState(
        workbook=wb,
        det_report=det_report,
        eap_report=sem_report.eap,
        interview_session=session,
    )

    compact_wb = NormalizedWorkbook(
        arquivo=wb.arquivo,
        tipo_arquivo=wb.tipo_arquivo,
        aba_orcamento_principal=wb.aba_orcamento_principal,
        total_sem_bdi_extraido=wb.total_sem_bdi_extraido,
        total_com_bdi_extraido=wb.total_com_bdi_extraido,
        bdi_declarado_pct=wb.bdi_declarado_pct,
        triagem=wb.triagem,
    )

    return {
        "session_id": session_id,
        "arquivo": wb.arquivo,
        "triagem": wb.triagem.model_dump() if wb.triagem else None,
        "resumo_deterministico": {
            "total_itens": det_report.total_itens_analisados,
            "total_sem_bdi": det_report.total_sem_bdi_recalculado,
            "total_com_bdi": det_report.total_com_bdi_recalculado,
            "bdi_declarado_pct": det_report.bdi_declarado_pct,
            "bdi_efetivo_global_pct": det_report.bdi_efetivo_global_pct,
        },
        "eap": sem_report.eap.model_dump(),
        "curva_abc": det_report.curva_abc.model_dump(),
        "entrevista": session.model_dump(),
        "stateless_payload": {
            "workbook": compact_wb.model_dump(),
            "det_report": det_report.model_dump(),
            "eap_report": sem_report.eap.model_dump(),
            "interview_session": session.model_dump(),
        },
    }


@app.post("/api/audit/interview/followups")
def interview_followups(payload: InterviewFollowupsPayload) -> dict:
    """Retorna perguntas condicionais antes da consolidação do parecer."""
    engine = DiagnosticInterviewEngine()
    questions = engine.build_follow_up_questions(payload.interview_session, payload.answers)
    return {"perguntas": [q.model_dump() for q in questions]}


@app.post("/api/audit/interview")
def submit_interview_stateless(payload: StatelessInterviewPayload) -> dict:
    """Endpoint stateless (compatível com Vercel Serverless) para a Camada 3.5."""
    engine = DiagnosticInterviewEngine()
    try:
        final_report = engine.apply_interview_answers(payload.interview_session, payload.answers)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    return {"parecer_final": final_report.model_dump()}


@app.post("/api/audit/export/html", response_class=HTMLResponse)
def export_html_stateless(payload: StatelessExportHtmlPayload) -> HTMLResponse:
    """Gera o Relatório Executivo HTML de forma stateless (Vercel-ready)."""
    html_str = export_executive_html(payload.workbook, payload.det_report, payload.final_report)
    return HTMLResponse(
        content=html_str,
        headers={"Content-Disposition": 'attachment; filename="relatorio_executivo_auditoria.html"'},
    )


@app.post("/api/audit/export/xlsx")
def export_xlsx_stateless(payload: StatelessExportXlsxPayload) -> Response:
    """Gera a planilha XLSX (5 abas Human-in-the-Loop) de forma stateless (Vercel-ready)."""
    with tempfile.TemporaryDirectory() as tmp:
        out_file = export_audit_xlsx(
            Path(tmp) / "auditoria_equalizacao.xlsx",
            payload.workbook,
            payload.det_report,
            payload.final_report,
            payload.eap_report,
        )
        content = out_file.read_bytes()
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="auditoria_equalizacao.xlsx"'},
    )


@app.post("/api/audit/{session_id}/interview")
def submit_interview(session_id: str, payload: InterviewAnswersPayload) -> dict:
    """Aplica as respostas de 1 clique da Camada 3.5 e consolida o parecer final."""
    state = _SESSIONS.get(session_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Sessão de auditoria não encontrada.")

    engine = DiagnosticInterviewEngine()
    try:
        final_report = engine.apply_interview_answers(state.interview_session, payload.answers)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    state.final_report = final_report

    return {
        "session_id": session_id,
        "parecer_final": final_report.model_dump(),
        "export_urls": {
            "html": f"/api/audit/{session_id}/export/html",
            "xlsx": f"/api/audit/{session_id}/export/xlsx",
        },
    }


@app.get("/api/audit/{session_id}/export/html", response_class=HTMLResponse)
def download_executive_html(session_id: str) -> HTMLResponse:
    state = _SESSIONS.get(session_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Sessão de auditoria não encontrada.")
    final_rep = state.final_report or DiagnosticInterviewEngine().apply_interview_answers(state.interview_session, {})
    html_str = export_executive_html(state.workbook, state.det_report, final_rep)
    return HTMLResponse(
        content=html_str,
        headers={"Content-Disposition": f'inline; filename="relatorio_executivo_{session_id}.html"'},
    )


@app.get("/api/audit/{session_id}/export/xlsx")
def download_audit_xlsx(session_id: str) -> FileResponse:
    state = _SESSIONS.get(session_id)
    if state is None:
        raise HTTPException(status_code=404, detail="Sessão de auditoria não encontrada.")
    final_rep = state.final_report or DiagnosticInterviewEngine().apply_interview_answers(state.interview_session, {})
    out_dir = Path(tempfile.gettempdir()) / "tcc_auditoria_exports"
    out_file = export_audit_xlsx(
        out_dir / f"auditoria_{session_id}.xlsx",
        state.workbook,
        state.det_report,
        final_rep,
        state.eap_report,
    )
    return FileResponse(
        path=out_file,
        filename=f"auditoria_equalizacao_{session_id}.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/api/equalize")
async def equalize_uploaded_proposals(
    files: list[UploadFile] = File(...),
    uf: str = Form(default="PR"),
    regime: SinapiRegime = Form(default="sem_desoneracao"),
) -> dict:
    """Recebe de 2 a 5 propostas concorrentes, audita e equaliza na EAP de 10 macroetapas."""
    if not (2 <= len(files) <= 5):
        raise HTTPException(status_code=400, detail="Envie entre 2 e 5 propostas para equalização.")

    proposals: list[ProposalInput] = []
    det_auditor = DeterministicAuditor(uf=uf, regime=regime)
    sem_auditor = SemanticAuditor()

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        total_bytes = 0
        try:
            for idx, upload in enumerate(files, start=1):
                path = await _save_upload_temp(upload, tmp_dir)
                total_bytes += path.stat().st_size
                if total_bytes > MAX_EQUALIZATION_TOTAL_BYTES:
                    raise ValueError("O conjunto de propostas excede o limite total de 50 MB.")
                wb = ingest_document(path)
                det = det_auditor.audit(wb)
                sem = sem_auditor.audit(wb, deterministic_report=det)
                original_name = Path(upload.filename or f"Proposta_{idx}").name
                proposals.append(
                    ProposalInput(
                        nome_proponente=Path(original_name).stem,
                        workbook=wb,
                        achados=det.achados + sem.achados,
                    )
                )
        except (ValueError, zipfile.BadZipFile, OSError) as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            raise HTTPException(
                status_code=400,
                detail="Uma das propostas é inválida ou não pôde ser processada. Verifique os arquivos enviados.",
            ) from exc

    try:
        eq_report = equalize_proposals(proposals)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    return eq_report.model_dump()
