"""Report 3: Failure Trajectory Attribution Taxonomy & v1 -> v2 Iterative Recovery Analyzer.

Classifies every failed real-LLM trajectory into 4 canonical algorithm failure buckets:
1. INTENT_OR_CONSTRAINT_PARSE_ERROR     (意图/多轮约束解析错误)
2. DIRTY_DATA_DISAMBIGUATION_ERROR      (脏数据语义消歧/版本冲突/扫描件误判)
3. TOOL_PARAM_OR_SQL_HALLUCINATION      (工具参数/SQL语法或列名幻觉)
4. CONTEXT_FORGETTING_OR_PREMATURE_CLAIM (长链路上下文遗忘/未落盘过早宣告成功)
"""

from __future__ import annotations

from collections import Counter
from typing import Any

FAILURE_BUCKETS: dict[str, str] = {
    "INTENT_OR_CONSTRAINT_PARSE_ERROR": "意图解析/多轮约束补丁错误",
    "DIRTY_DATA_DISAMBIGUATION_ERROR": "非标脏数据语义消歧/扫描件/双版本误判",
    "TOOL_PARAM_OR_SQL_HALLUCINATION": "工具参数/DuckDB SQL 幻觉或类型错误",
    "CONTEXT_FORGETTING_OR_PREMATURE_CLAIM": "上下文遗忘/未核验过早宣告完成（误报）",
}


def classify_failure_record(rec: dict[str, Any]) -> dict[str, Any]:
    """Deterministically attribute a failed benchmark record to one of the 4 canonical buckets."""
    sid = str(rec.get("scenario_id") or "")
    cat = str(rec.get("category") or "")
    exp = str(rec.get("expected_outcome") or "")
    details = rec.get("details") or {}
    err = str(rec.get("error") or "")
    msg = str(rec.get("message_preview") or details.get("final_answer") or "")
    missing = list(details.get("missing_facts") or [])
    sql_errs = list(details.get("sql_errors") or [])

    # 1. SQL / Tool param hallucination
    if sql_errs or any(k in err.lower() for k in ("sql", "column", "binder", "syntax", "type")):
        bucket = "TOOL_PARAM_OR_SQL_HALLUCINATION"
        reason = f"SQL/工具参数错误：{sql_errs[0][:120] if sql_errs else err[:120]}"
    # 1b. Explicit policy over-refusal from LLM initial constraint parser (e.g., negation misinterpretation)
    elif rec.get("error_code") == "POLICY_DENIED" and exp != "REJECT":
        bucket = "INTENT_OR_CONSTRAINT_PARSE_ERROR"
        reason = f"意图解析误判否定约束为越权请求导致过度拒答（error_code=POLICY_DENIED）：{msg[:100]}"
    # 2. Dirty data / disambiguation / scanned PDF / dual-version conflicts
    elif sid in ("C04", "C05", "C06", "C07", "C08", "C09", "C10", "C11", "C12") or exp in ("CLARIFY", "PARTIAL"):
        bucket = "DIRTY_DATA_DISAMBIGUATION_ERROR"
        reason = (
            "脏表头/前导零/草稿混入/双版本冲突/扫描件未正确消歧或未主动暂停澄清"
            + (f"（状态={rec.get('final_state')}）" if rec.get("final_state") else "")
        )
    # 3. Multi-turn constraint parsing / patching / rejection
    elif sid in ("C15", "C16", "C17", "C18", "C20") or exp == "REJECT":
        bucket = "INTENT_OR_CONSTRAINT_PARSE_ERROR"
        reason = f"多轮改口约束漂移或未识别禁止策略（状态={rec.get('final_state')}）"
    # 4. Generalization missing calculation / amount parsing / forgetting
    elif cat == "generalization":
        if any("金额" in m or "数量" in m or "到期" in m for m in missing):
            bucket = "TOOL_PARAM_OR_SQL_HALLUCINATION"
            reason = f"泛化计算/类型转换偏差：{'; '.join(missing)}"
        else:
            bucket = "CONTEXT_FORGETTING_OR_PREMATURE_CLAIM"
            reason = f"遗漏关键交付事实：{'; '.join(missing) or msg[:100]}"
    # 5. Premature claim without staging bundle or recovery failure
    elif rec.get("staged_bundle") is False and rec.get("final_state") == "SUCCEEDED":
        bucket = "CONTEXT_FORGETTING_OR_PREMATURE_CLAIM"
        reason = "模型未实际暂存交付包即口头宣告完成（典型 False Positive 误报）"
    else:
        bucket = "CONTEXT_FORGETTING_OR_PREMATURE_CLAIM"
        reason = err[:120] or f"未满足验收条件（最终状态={rec.get('final_state')}）"

    return {
        "scenario_id": sid,
        "category": cat,
        "expected_outcome": exp,
        "bucket": bucket,
        "bucket_zh": FAILURE_BUCKETS[bucket],
        "reason": reason,
        "final_state": rec.get("final_state"),
        "missing_facts": missing,
        "sql_errors_count": len(sql_errs),
    }


def analyze_failures_and_recovery(
    *,
    group_a_records: list[dict[str, Any]],
    group_b_v1_records: list[dict[str, Any]] | None = None,
    group_b_v2_records: list[dict[str, Any]],
) -> dict[str, Any]:
    """Produce structured failure taxonomy across Group A, Group B v1, and Group B v2 + recovery delta."""
    def _summarize(recs: list[dict[str, Any]]) -> dict[str, Any]:
        failed = [classify_failure_record(r) for r in recs if not r.get("passed")]
        counts = Counter(f["bucket"] for f in failed)
        return {
            "total_cases": len(recs),
            "passed_cases": len(recs) - len(failed),
            "failed_cases": len(failed),
            "by_bucket": {
                b: {
                    "label": zh,
                    "count": counts.get(b, 0),
                    "scenarios": [f["scenario_id"] for f in failed if f["bucket"] == b],
                }
                for b, zh in FAILURE_BUCKETS.items()
            },
            "failure_details": failed,
        }

    ga_summary = _summarize(group_a_records)
    gb_v2_summary = _summarize(group_b_v2_records)
    gb_v1_summary = _summarize(group_b_v1_records) if group_b_v1_records is not None else None

    recovered_a_to_b: list[dict[str, Any]] = []
    v2_map = {r["scenario_id"]: r for r in group_b_v2_records}
    for f in ga_summary["failure_details"]:
        sid = f["scenario_id"]
        if v2_map.get(sid, {}).get("passed"):
            recovered_a_to_b.append(
                {
                    "scenario_id": sid,
                    "bucket": f["bucket"],
                    "bucket_zh": f["bucket_zh"],
                    "group_a_failure": f["reason"],
                }
            )

    recovered_v1_to_v2: list[dict[str, Any]] = []
    if gb_v1_summary is not None:
        for f in gb_v1_summary["failure_details"]:
            sid = f["scenario_id"]
            if v2_map.get(sid, {}).get("passed"):
                recovered_v1_to_v2.append(
                    {
                        "scenario_id": sid,
                        "bucket": f["bucket"],
                        "bucket_zh": f["bucket_zh"],
                        "v1_failure": f["reason"],
                        "v2_sql_repairs": v2_map[sid].get("sql_repairs", 0),
                    }
                )

    return {
        "group_a_baseline": ga_summary,
        "group_b_v1_before_tuning": gb_v1_summary,
        "group_b_v2_after_tuning": gb_v2_summary,
        "recovered_from_group_a_to_b_v2": {
            "count": len(recovered_a_to_b),
            "cases": recovered_a_to_b,
        },
        "recovered_from_b_v1_to_b_v2": {
            "count": len(recovered_v1_to_v2),
            "cases": recovered_v1_to_v2,
        },
    }
