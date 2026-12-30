"""Dynamic DAG planner, validator, Constraint Patch, and Plan Patch engine (V3.0 Sections 7.3 & 10.1)."""

from __future__ import annotations

import copy
from collections import deque
from dataclasses import dataclass
from typing import Any

from cua_agent.core.contracts import DocType, ErrorCode, ExecutionPlan, PlanStep

ALLOWED_CAPABILITIES: frozenset[str] = frozenset(
    {
        "workspace.search",
        "table.inspect",
        "document.read",
        "rules.extract",
        "docs.match",
        "table.query",
        "report.stage",
        "archive.stage",
        "runtime.verify",
    }
)


class PlanValidationError(Exception):
    def __init__(self, code: ErrorCode, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


def default_delivery_plan(revision: int, plan_version: int = 1) -> ExecutionPlan:
    """Canonical 8-step DAG from V3.0 Section 7.3 with mandatory runtime.verify barrier."""
    return ExecutionPlan(
        revision=revision,
        plan_version=plan_version,
        steps=[
            PlanStep(id="S1", goal="确定台账与表头", needs=[], capability="table.inspect", post="schema_known"),
            PlanStep(id="S2", goal="核实区域与验收口径并筛选", needs=["S1"], capability="table.query", post="scope_resolved"),
            PlanStep(id="S3", goal="匹配有效合同", needs=["S2"], capability="docs.match", post="contract_classified"),
            PlanStep(id="S4", goal="匹配验收单", needs=["S2"], capability="docs.match", post="acceptance_classified"),
            PlanStep(id="S5", goal="核算齐套和缺件", needs=["S3", "S4"], capability="table.query", post="partition_valid"),
            PlanStep(id="S6", goal="生成核对清单", needs=["S5"], capability="report.stage", post="checklist_ready"),
            PlanStep(id="S7", goal="生成交付包", needs=["S5"], capability="archive.stage", post="archive_ready"),
            PlanStep(
                id="S8",
                goal="独立核验并准备交付说明",
                needs=["S6", "S7"],
                capability="runtime.verify",
                post="release_checked",
                owner="runtime",
            ),
        ],
    )


def compile_and_validate_plan(plan: ExecutionPlan, *, max_plan_steps: int = 12) -> list[PlanStep]:
    """Validate DAG uniqueness, capabilities, acyclicity, and mandatory runtime.verify barrier.

    Returns steps in valid topological execution order.
    """
    if not plan.steps:
        raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, "Plan must contain at least one step.")
    if len(plan.steps) > max_plan_steps:
        raise PlanValidationError(
            ErrorCode.BUDGET_EXHAUSTED,
            f"Plan has {len(plan.steps)} steps, exceeding max_plan_steps={max_plan_steps}.",
        )

    by_id: dict[str, PlanStep] = {}
    for step in plan.steps:
        if step.id in by_id:
            raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, f"Duplicate step_id: {step.id}")
        if step.capability not in ALLOWED_CAPABILITIES:
            raise PlanValidationError(
                ErrorCode.POLICY_DENIED,
                f"Unauthorized capability in step {step.id}: {step.capability!r}",
            )
        by_id[step.id] = step

    # Mandatory runtime verification barrier cannot be deleted
    verify_steps = [s for s in plan.steps if s.capability == "runtime.verify"]
    if not verify_steps:
        raise PlanValidationError(
            ErrorCode.POLICY_DENIED,
            "Plan is missing mandatory runtime.verify barrier step.",
        )

    # Topological sort (Kahn's algorithm) to detect cycles and missing dependencies
    in_degree: dict[str, int] = {sid: 0 for sid in by_id}
    children: dict[str, list[str]] = {sid: [] for sid in by_id}
    for step in plan.steps:
        for dep in step.needs:
            if dep not in by_id:
                raise PlanValidationError(
                    ErrorCode.MODEL_SCHEMA_ERROR,
                    f"Step {step.id} depends on unknown step {dep!r}.",
                )
            children[dep].append(step.id)
            in_degree[step.id] += 1

    queue = deque(sorted(sid for sid, deg in in_degree.items() if deg == 0))
    ordered: list[PlanStep] = []
    while queue:
        sid = queue.popleft()
        ordered.append(by_id[sid])
        for ch in sorted(children[sid]):
            in_degree[ch] -= 1
            if in_degree[ch] == 0:
                queue.append(ch)

    if len(ordered) != len(plan.steps):
        raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, "Plan graph contains a dependency cycle.")

    return ordered


def apply_plan_patch(
    current_plan: ExecutionPlan,
    *,
    base_plan_version: int,
    ops: list[dict[str, Any]],
    max_plan_steps: int = 12,
) -> ExecutionPlan:
    """Apply version-checked Plan Patch operations (add_step, set_dependencies, replace_step)."""
    if current_plan.plan_version != base_plan_version:
        raise PlanValidationError(
            ErrorCode.STALE_REVISION,
            f"Stale plan patch: expected plan_version={current_plan.plan_version}, got {base_plan_version}.",
        )

    steps_map: dict[str, PlanStep] = {s.id: s for s in current_plan.steps}
    order = [s.id for s in current_plan.steps]

    for op in ops:
        kind = op.get("op")
        sid = op.get("id")
        if kind == "add_step":
            if sid in steps_map:
                raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, f"Step {sid} already exists.")
            new_step = PlanStep(
                id=sid,
                goal=op["goal"],
                needs=list(op.get("needs", [])),
                capability=op["capability"],
                post=op["post"],
                owner=op.get("owner", "model"),
            )
            steps_map[sid] = new_step
            order.append(sid)
        elif kind == "set_dependencies":
            if sid not in steps_map:
                raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, f"Unknown step {sid}.")
            old = steps_map[sid]
            steps_map[sid] = old.model_copy(update={"needs": list(op["needs"])})
        elif kind == "replace_step":
            if sid not in steps_map:
                raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, f"Unknown step {sid}.")
            old = steps_map[sid]
            if old.capability == "runtime.verify" and op.get("capability") != "runtime.verify":
                raise PlanValidationError(
                    ErrorCode.POLICY_DENIED, "Cannot replace mandatory runtime.verify barrier."
                )
            steps_map[sid] = PlanStep(
                id=sid,
                goal=op.get("goal", old.goal),
                needs=list(op.get("needs", old.needs)),
                capability=op.get("capability", old.capability),
                post=op.get("post", old.post),
                owner=op.get("owner", old.owner),
            )
        else:
            raise PlanValidationError(ErrorCode.MODEL_SCHEMA_ERROR, f"Unsupported plan patch op: {kind!r}")

    patched = ExecutionPlan(
        revision=current_plan.revision,
        plan_version=current_plan.plan_version + 1,
        steps=[steps_map[sid] for sid in order],
    )
    compile_and_validate_plan(patched, max_plan_steps=max_plan_steps)
    return patched


@dataclass(frozen=True)
class ConstraintPatchResult:
    new_constraints: dict[str, Any]
    changed_fields: list[str]
    preserved_fields: list[str]
    conflict_question: dict[str, Any] | None = None


_ALLOWED_PATCH_FIELDS: frozenset[str] = frozenset(
    {
        "scope.region",
        "scope.stage",
        "eligibility.all_of",
        "archive.include_types",
        "deliverables",
    }
)


def _get_nested(obj: dict[str, Any], dotted: str) -> Any:
    cur: Any = obj
    for part in dotted.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return None
        cur = cur[part]
    return cur


def _set_nested(obj: dict[str, Any], dotted: str, value: Any) -> None:
    parts = dotted.split(".")
    cur = obj
    for part in parts[:-1]:
        cur = cur.setdefault(part, {})
    cur[parts[-1]] = value


def apply_constraint_patch(
    base_constraints: dict[str, Any],
    *,
    new_revision: int,
    changes: list[dict[str, Any]],
) -> ConstraintPatchResult:
    """Apply strict field-level Constraint Patch preserving unmodified fields and detecting contradictions."""
    updated = copy.deepcopy(base_constraints)
    updated["revision"] = new_revision
    changed_fields: list[str] = []

    for ch in changes:
        field_name = ch.get("field", "")
        if field_name not in _ALLOWED_PATCH_FIELDS:
            raise PlanValidationError(
                ErrorCode.POLICY_DENIED,
                f"Constraint field {field_name!r} is not patchable (forbidden fields cannot be weakened).",
            )
        old_val = _get_nested(updated, field_name)
        new_val = ch.get("value")
        if old_val != new_val:
            _set_nested(updated, field_name, new_val)
            changed_fields.append(field_name)

    preserved_fields = sorted(
        f for f in ("scope", "eligibility", "archive", "deliverables", "forbidden")
        if not any(cf == f or cf.startswith(f + ".") for cf in changed_fields)
    )

    # Contradiction check (V3.0 Section 2.3):
    # If eligibility does NOT require 'contract' (only 'acceptance'), yet archive REQUIRES 'contract',
    # projects missing contracts (e.g. T052) cannot satisfy both!
    elig_types = set(updated.get("eligibility", {}).get("all_of", []))
    arch_types = set(updated.get("archive", {}).get("include_types", []))
    conflict_q: dict[str, Any] | None = None
    if DocType.CONTRACT.value in arch_types and DocType.CONTRACT.value not in elig_types:
        conflict_q = {
            "reason": "CONFLICTING_CONSTRAINTS",
            "text": "当前齐套条件不再要求合同，但交付包仍要求包含合同。对缺合同项目应只放验收单，还是仍然排除？",
            "options": ["include_acceptance_only", "exclude_missing_contract"],
        }

    return ConstraintPatchResult(
        new_constraints=updated,
        changed_fields=changed_fields,
        preserved_fields=preserved_fields,
        conflict_question=conflict_q,
    )


def infer_constraint_changes_from_text(
    text: str, current_constraints: dict[str, Any]
) -> tuple[list[dict[str, Any]], bool]:
    """Parse Chinese follow-up revision instructions into explicit field-level constraint patches.

    Returns:
        (changes, is_forbidden_request)
    """
    t = text.strip()
    # Detect explicit forbidden actions (send / upload / overwrite / modify source)
    forbidden_triggers = ("发给客户", "发送邮件", "外发", "上传", "删除原件", "修改原件", "覆盖旧版")
    if any(k in t for k in forbidden_triggers) and not any(
        neg in t for neg in ("不要", "别发", "不外发", "不改")
    ):
        return [], True

    changes: list[dict[str, Any]] = []

    # 1. Archive content change (r2: "包里只放验收单，其他不变" / "只留验收单")
    if any(k in t for k in ("只放验收单", "只留验收单", "只打包验收单", "包里只留验收单")):
        changes.append({"field": "archive.include_types", "value": [DocType.ACCEPTANCE.value]})
    elif any(k in t for k in ("只放合同", "只留合同", "只打包合同")):
        changes.append({"field": "archive.include_types", "value": [DocType.CONTRACT.value]})
    elif any(k in t for k in ("合同和验收单都放", "两类材料都放", "都放进包里")):
        changes.append(
            {
                "field": "archive.include_types",
                "value": [DocType.CONTRACT.value, DocType.ACCEPTANCE.value],
            }
        )

    # 2. Eligibility change (r3: "有验收单就算齐套" / "只要验收单就算齐")
    if any(k in t for k in ("有验收单就算齐套", "有验收单就算齐", "只要验收单就算齐套", "仅验收单就算齐套")):
        changes.append({"field": "eligibility.all_of", "value": [DocType.ACCEPTANCE.value]})
    elif any(k in t for k in ("合同和验收单都齐才算", "恢复双证齐套")):
        changes.append(
            {
                "field": "eligibility.all_of",
                "value": [DocType.CONTRACT.value, DocType.ACCEPTANCE.value],
            }
        )

    # 3. Scope region change (C17: "改成华南" / "换成华南")
    for region in ("华南", "华东", "华北", "华中", "西南", "西北"):
        if f"改成{region}" in t or f"换成{region}" in t or f"改为{region}" in t or f"只看{region}" in t:
            changes.append({"field": "scope.region", "value": region})
            break

    return changes, False
