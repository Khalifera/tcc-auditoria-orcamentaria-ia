"""Motores de Auditoria e Equalização (Camadas 2, 3, 3.5 e 4)."""

from src.engine.deterministic_auditor import DeterministicAuditor, audit_deterministic
from src.engine.diagnostic_interview import (
    DiagnosticInterviewEngine,
    DismissedFinding,
    FinalAuditReport,
    InterviewSession,
)
from src.engine.eap_classifier import (
    EAPClassificationReport,
    EAPClassifiedItem,
    EAPClassifier,
    EAPGroupSummary,
    classify_eap,
)
from src.engine.equalizer import (
    EqualizationReport,
    EqualizedEAPRow,
    EqualizedProposal,
    JogoPlanilhaAnalysis,
    MultiProposalEqualizer,
    ProposalInput,
    equalize_proposals,
)
from src.engine.models import (
    CERTAINTY_LABELS,
    AuditFinding,
    CurvaABCItem,
    CurvaABCResult,
    DeterministicAuditReport,
)
from src.engine.semantic_auditor import (
    GeminiStructuredClient,
    SemanticAuditReport,
    SemanticAuditor,
    SemanticFindingDraft,
    SemanticLLMResponse,
    StructuredLLMClient,
    build_semantic_prompt,
)

__all__ = [
    "AuditFinding",
    "CERTAINTY_LABELS",
    "CurvaABCItem",
    "CurvaABCResult",
    "DeterministicAuditReport",
    "DeterministicAuditor",
    "DiagnosticInterviewEngine",
    "DismissedFinding",
    "EAPClassificationReport",
    "EAPClassifiedItem",
    "EAPClassifier",
    "EAPGroupSummary",
    "EqualizationReport",
    "EqualizedEAPRow",
    "EqualizedProposal",
    "FinalAuditReport",
    "GeminiStructuredClient",
    "InterviewSession",
    "JogoPlanilhaAnalysis",
    "MultiProposalEqualizer",
    "ProposalInput",
    "SemanticAuditReport",
    "SemanticAuditor",
    "SemanticFindingDraft",
    "SemanticLLMResponse",
    "StructuredLLMClient",
    "audit_deterministic",
    "build_semantic_prompt",
    "classify_eap",
    "equalize_proposals",
]
