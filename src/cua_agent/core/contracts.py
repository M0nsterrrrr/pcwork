"""Strict domain contracts for the Cloud PC Office Agent (V3.0 MVP)."""

from __future__ import annotations

from enum import StrEnum
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


# --- Fixed deliverable file names (V3.0 Section 2.4 & 12.1) ---

ARCHIVE_FILENAME = "交付材料.zip"
CHECKLIST_FILENAME = "核对清单.xlsx"
SUMMARY_FILENAME = "交付说明.md"
MANIFEST_FILENAME = "manifest.json"

REQUIRED_DELIVERABLE_FILES: tuple[str, ...] = (
    ARCHIVE_FILENAME,
    CHECKLIST_FILENAME,
    SUMMARY_FILENAME,
    MANIFEST_FILENAME,
)

# --- Fixed checklist schema (V3.0 Section 12.1) ---

SHEET_DETAIL = "项目明细"
SHEET_MISSING = "缺件"
SHEET_EXCEPTION = "例外"

CHECKLIST_SHEETS: dict[str, tuple[str, ...]] = {
    SHEET_DETAIL: (
        "项目编号",
        "原地区",
        "规范地区",
        "原状态",
        "范围判定",
        "齐套判定",
        "合同引用",
        "验收单引用",
        "规则引用",
    ),
    SHEET_MISSING: (
        "项目编号",
        "必需材料类型",
        "未满足原因",
        "依据",
    ),
    SHEET_EXCEPTION: (
        "对象引用",
        "问题类型",
        "影响",
        "处理决定",
        "决定来源",
    ),
}


class DocType(StrEnum):
    CONTRACT = "contract"
    ACCEPTANCE = "acceptance"


class ScopeStatus(StrEnum):
    IN_SCOPE = "IN_SCOPE"
    OUT_OF_SCOPE = "OUT_OF_SCOPE"
    PENDING_SCOPE = "PENDING_SCOPE"


class EligibilityStatus(StrEnum):
    ELIGIBLE = "ELIGIBLE"
    MISSING = "MISSING"
    UNRESOLVED = "UNRESOLVED"
    NOT_APPLICABLE = "NOT_APPLICABLE"


class TaskState(StrEnum):
    QUEUED = "QUEUED"
    RUNNING = "RUNNING"
    WAITING_INPUT = "WAITING_INPUT"
    WAITING_AUTH = "WAITING_AUTH"
    PAUSED = "PAUSED"
    VERIFYING = "VERIFYING"
    PUBLISHING = "PUBLISHING"
    RECONCILING = "RECONCILING"
    MANUAL_REVIEW = "MANUAL_REVIEW"
    CANCELLING = "CANCELLING"
    CANCELLED = "CANCELLED"
    SUCCEEDED = "SUCCEEDED"
    PARTIAL = "PARTIAL"
    FAILED = "FAILED"
    SUPERSEDED = "SUPERSEDED"


class StepState(StrEnum):
    PENDING = "PENDING"
    READY = "READY"
    RUNNING = "RUNNING"
    DONE = "DONE"
    WAITING = "WAITING"
    RETRYABLE = "RETRYABLE"
    FAILED = "FAILED"
    INVALIDATED = "INVALIDATED"
    REUSED = "REUSED"


class EffectState(StrEnum):
    PREPARED = "PREPARED"
    IN_FLIGHT = "IN_FLIGHT"
    VERIFIED = "VERIFIED"
    UNKNOWN = "UNKNOWN"
    RECONCILING = "RECONCILING"
    NOT_APPLIED = "NOT_APPLIED"
    CONFLICT = "CONFLICT"
    ABORTED = "ABORTED"


class ErrorCode(StrEnum):
    INPUT_BUSY = "INPUT_BUSY"
    INPUT_CHANGED = "INPUT_CHANGED"
    ACCESS_DENIED = "ACCESS_DENIED"
    AMBIGUOUS_VERSION = "AMBIGUOUS_VERSION"
    UNSUPPORTED_FORMAT = "UNSUPPORTED_FORMAT"
    QUERY_REJECTED = "QUERY_REJECTED"
    MODEL_SCHEMA_ERROR = "MODEL_SCHEMA_ERROR"
    VERIFICATION_FAILED = "VERIFICATION_FAILED"
    EFFECT_UNKNOWN = "EFFECT_UNKNOWN"
    STALE_REVISION = "STALE_REVISION"
    BUDGET_EXHAUSTED = "BUDGET_EXHAUSTED"
    POLICY_DENIED = "POLICY_DENIED"


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid", frozen=True)


# --- Manifest & Deliverable Contracts (V3.0 Section 12.4) ---


class ManifestCounts(StrictModel):
    in_scope: int = Field(ge=0)
    eligible: int = Field(ge=0)
    missing_projects: int = Field(ge=0)
    unresolved: int = Field(ge=0)


class ManifestFileEntry(StrictModel):
    name: str
    digest: str = Field(min_length=64, max_length=64)
    size_bytes: int = Field(ge=0)


class ManifestArchiveMember(StrictModel):
    name: str
    project_id: str
    doc_type: DocType
    source_ref: str
    digest: str = Field(min_length=64, max_length=64)


class DeliveryManifest(StrictModel):
    schema_version: Literal["1.0"] = "1.0"
    task_id: str
    revision: int = Field(ge=1)
    snapshot_ref: str
    digest_algorithm: Literal["SHA-256"] = "SHA-256"
    eligibility: list[DocType]
    include_types: list[DocType]
    counts: ManifestCounts
    files: list[ManifestFileEntry]
    archive_members: list[ManifestArchiveMember]


# --- Constraints & Planning Contracts (V3.0 Sections 7.2, 7.3, 10.1) ---


class ConstraintSet(StrictModel):
    task_id: str
    revision: int = Field(ge=1)
    intent: str
    scope: dict[str, Any]
    field_map: dict[str, str] = Field(default_factory=dict)
    rule_refs: list[str] = Field(default_factory=list)
    eligibility: dict[str, list[DocType]]
    archive: dict[str, list[DocType]]
    deliverables: list[str]
    forbidden: list[str]
    unresolved: list[str] = Field(default_factory=list)
    user_resolutions: dict[str, Any] = Field(default_factory=dict)


class PlanStep(StrictModel):
    id: str
    goal: str
    needs: list[str] = Field(default_factory=list)
    capability: str
    post: str
    owner: Literal["model", "runtime"] = "model"


class ExecutionPlan(StrictModel):
    revision: int = Field(ge=1)
    plan_version: int = Field(ge=1)
    steps: list[PlanStep]


class VerificationReport(StrictModel):
    status: Literal["PASS", "FAIL", "UNKNOWN"]
    requirement: str
    expected_count: int | None = None
    actual_count: int | None = None
    missing: list[str] = Field(default_factory=list)
    unexpected: list[str] = Field(default_factory=list)
    affected_steps: list[str] = Field(default_factory=list)
    evidence_refs: list[str] = Field(default_factory=list)
    publish_allowed: bool
    details: dict[str, Any] = Field(default_factory=dict)
