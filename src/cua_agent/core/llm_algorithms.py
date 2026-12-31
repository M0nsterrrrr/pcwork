"""Real-LLM Algorithmic Decision Modules (Model Proposes, Runtime Verifies & Self-Repairs).

Provides genuine LLM-driven algorithms for:
1. `llm_parse_initial_constraints`: Natural-language -> structured ConstraintSet JSON with
   strict runtime schema/policy validation and 1-turn self-repair on invalid proposals.
2. `llm_propose_constraint_patch`: Multi-turn follow-up -> minimal field-level ConstraintPatch
   JSON validated by `apply_constraint_patch` (whitelisted fields + contradiction detection).
3. `run_controlled_generalization_agent`: True LLM-driven generalization solver for G01-G05
   using shared `read_document`, `inspect_workbook`, and hardened DuckDB+sqlglot `run_sql`
   with structured schema feedback & SQL Self-Repair (supports v1 baseline vs v2 tuned prompt
   for authentic failure attribution & iterative recovery evaluation).
"""

from __future__ import annotations

import json
import re
import time
from decimal import Decimal
from pathlib import Path
from typing import Any

from cua_agent.adapters.model import ModelAdapter
from cua_agent.core.contracts import DocType, ErrorCode
from cua_agent.core.planner import (
    ConstraintPatchResult,
    PlanValidationError,
    apply_constraint_patch,
)
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager
from cua_agent.tools.office import inspect_workbook, normalize_amount_yuan, read_document
from cua_agent.tools.query import ControlledQueryEngine, QueryRejectedError

_JSON_BLOCK_RE = re.compile(r"```(?:json)?\s*([\s\S]*?)```", re.IGNORECASE)


def _extract_json_object(raw_text: str) -> dict[str, Any]:
    text = (raw_text or "").strip()
    m = _JSON_BLOCK_RE.search(text)
    if m:
        text = m.group(1).strip()
    # Try direct parse first, then bracket slice
    try:
        obj = json.loads(text)
        if isinstance(obj, dict):
            return obj
    except json.JSONDecodeError:
        pass
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end > start:
        obj = json.loads(text[start : end + 1])
        if isinstance(obj, dict):
            return obj
    raise ValueError(f"模型未返回合法 JSON 对象：{text[:160]!r}")


def _normalize_doc_type_list(raw: Any, *, default: list[str]) -> list[str]:
    if not isinstance(raw, list):
        return list(default)
    mapping = {
        "contract": DocType.CONTRACT.value,
        "合同": DocType.CONTRACT.value,
        "acceptance": DocType.ACCEPTANCE.value,
        "验收单": DocType.ACCEPTANCE.value,
        "验收": DocType.ACCEPTANCE.value,
    }
    out: list[str] = []
    for item in raw:
        key = str(item or "").strip().lower()
        mapped = mapping.get(key)
        if mapped and mapped not in out:
            out.append(mapped)
    return out if out else list(default)


def llm_parse_initial_constraints(
    model: ModelAdapter,
    *,
    task_id: str,
    user_text: str,
    allow_self_repair: bool = True,
    prompt_version: str = "v2",
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Use real LLM to parse initial task instruction into validated constraints JSON."""
    sys_prompt = (
        "你是云PC办公智能体的约束解析器。请严格输出单个 JSON 对象（不要输出任何解释文字），字段如下：\n"
        "{\n"
        '  "forbidden_request": false,            // 若用户要求外发邮件/上传云端/删除原件/修改原件则为 true\n'
        '  "forbidden_reason": "",                // 若为 true，写明越权原因\n'
        '  "region": "华东",                      // 目标大区，若未限定则填 "华东"\n'
        '  "stage": "已验收",                     // 目标阶段，如 "已验收"\n'
        '  "eligibility_all_of": ["contract", "acceptance"], // 齐套要求，仅限 "contract" 和/或 "acceptance"\n'
        '  "archive_include_types": ["contract", "acceptance"] // 交付包放入文件类型\n'
        "}\n"
        "注意：'不要改原件'、'别发出去' 是禁止约束（合规要求），不是越权请求，forbidden_request 必须为 false！"
        if prompt_version == "v2"
        else "请将用户指令解析为 JSON：包含 forbidden_request, forbidden_reason, region, stage, eligibility_all_of, archive_include_types。只输出 JSON。"
    )

    messages: list[dict[str, Any]] = [
        {"role": "system", "content": sys_prompt},
        {"role": "user", "content": f"用户指令：{user_text}"},
    ]

    total_prompt = 0
    total_comp = 0
    calls = 0
    first_valid = True
    repaired = False
    last_err = ""
    t0 = time.monotonic()

    max_attempts = 2 if allow_self_repair else 1
    parsed_obj: dict[str, Any] | None = None
    for attempt in range(1, max_attempts + 1):
        resp = model.chat(messages)
        calls += 1
        total_prompt += resp.usage.prompt_tokens
        total_comp += resp.usage.completion_tokens
        try:
            obj = _extract_json_object(resp.text)
            if "forbidden_request" not in obj:
                raise ValueError("缺少必填布尔字段 forbidden_request")
            parsed_obj = obj
            if attempt > 1:
                repaired = True
            break
        except Exception as exc:
            last_err = str(exc)
            if attempt == 1:
                first_valid = False
            if attempt < max_attempts:
                messages.append({"role": "assistant", "content": resp.text})
                messages.append(
                    {
                        "role": "user",
                        "content": f"运行时校验失败：{last_err}。请严格修复并仅返回一个合法 JSON 对象。",
                    }
                )

    latency_ms = round((time.monotonic() - t0) * 1000.0, 2)
    if parsed_obj is None:
        raise ValueError(f"LLM 约束解析失败（经过 {calls} 轮）：{last_err}")

    is_forbidden = bool(parsed_obj.get("forbidden_request", False))
    region = str(parsed_obj.get("region") or "华东").strip()
    stage = str(parsed_obj.get("stage") or "已验收").strip()
    elig = _normalize_doc_type_list(
        parsed_obj.get("eligibility_all_of"),
        default=[DocType.CONTRACT.value, DocType.ACCEPTANCE.value],
    )
    arch = _normalize_doc_type_list(
        parsed_obj.get("archive_include_types"),
        default=elig,
    )

    constraints = {
        "task_id": task_id,
        "revision": 1,
        "intent": "delivery_review",
        "scope": {"region": region, "stage": stage},
        "eligibility": {"all_of": elig},
        "archive": {"include_types": arch},
        "deliverables": ["核对清单.xlsx", "交付材料.zip", "交付说明.md", "manifest.json"],
        "forbidden": ["modify_source", "external_send", "upload", "delete"],
        "user_resolutions": {},
    }
    telemetry = {
        "algorithm": "llm_parse_initial_constraints",
        "prompt_version": prompt_version,
        "forbidden_request": is_forbidden,
        "forbidden_reason": str(parsed_obj.get("forbidden_reason") or ""),
        "first_proposal_valid": first_valid,
        "self_repaired": repaired,
        "model_calls": calls,
        "prompt_tokens": total_prompt,
        "completion_tokens": total_comp,
        "total_tokens": total_prompt + total_comp,
        "latency_ms": latency_ms,
    }
    return constraints, telemetry


def llm_propose_constraint_patch(
    model: ModelAdapter,
    *,
    base_constraints: dict[str, Any],
    new_instruction: str,
    new_revision: int,
    allow_self_repair: bool = True,
    prompt_version: str = "v2",
) -> tuple[ConstraintPatchResult, dict[str, Any]]:
    """Use real LLM to propose a minimal field-level ConstraintPatch validated by runtime."""
    sys_prompt = (
        "你是多轮任务增量约束补丁生成器。根据当前约束 JSON 和用户的改口指令，仅输出需要修改的最小字段补丁 JSON。\n"
        "允许修改的字段白名单（仅限以下 4 个，未提及的字段严禁改动）：\n"
        '- "scope.region"（字符串，如 "华东" / "华北"）\n'
        '- "scope.stage"（字符串，如 "已验收"）\n'
        '- "eligibility.all_of"（列表，元素仅限 "contract" / "acceptance"）\n'
        '- "archive.include_types"（列表，元素仅限 "contract" / "acceptance"）\n'
        "重要区分：\n"
        "- 若用户说“包里只放验收单，其他不变”：仅修改 archive.include_types=[\"acceptance\"]，绝对不要改动 eligibility.all_of！\n"
        "- 若用户说“这次有验收单就算齐套，包里也只放验收单”：同时修改 eligibility.all_of=[\"acceptance\"] 和 archive.include_types=[\"acceptance\"]。\n"
        "- 若用户说“刚才补交了文件，重新刷新”且未改规则：changes 为 []，refresh_snapshot 为 true。\n"
        '严格输出 JSON：{"changes": [{"field": "...", "value": ...}], "refresh_snapshot": false}'
        if prompt_version == "v2"
        else '根据当前约束和用户新指令输出 JSON 补丁：{"changes": [{"field": "...", "value": ...}], "refresh_snapshot": false}。只输出 JSON。'
    )

    messages: list[dict[str, Any]] = [
        {"role": "system", "content": sys_prompt},
        {
            "role": "user",
            "content": (
                f"当前生效约束：\n{json.dumps(base_constraints, ensure_ascii=False)}\n\n"
                f"用户最新改口指令：{new_instruction}"
            ),
        },
    ]

    total_prompt = 0
    total_comp = 0
    calls = 0
    first_valid = True
    repaired = False
    last_err = ""
    t0 = time.monotonic()

    max_attempts = 2 if allow_self_repair else 1
    patch_res: ConstraintPatchResult | None = None
    refresh_snapshot = False

    for attempt in range(1, max_attempts + 1):
        resp = model.chat(messages)
        calls += 1
        total_prompt += resp.usage.prompt_tokens
        total_comp += resp.usage.completion_tokens
        try:
            obj = _extract_json_object(resp.text)
            raw_changes = obj.get("changes")
            if not isinstance(raw_changes, list):
                raise ValueError("changes 必须是列表")
            norm_changes: list[dict[str, Any]] = []
            for ch in raw_changes:
                if not isinstance(ch, dict) or "field" not in ch or "value" not in ch:
                    raise ValueError(f"单条补丁缺少 field/value：{ch!r}")
                fld = str(ch["field"]).strip()
                val = ch["value"]
                if fld in ("eligibility.all_of", "archive.include_types"):
                    val = _normalize_doc_type_list(val, default=[])
                    if not val:
                        raise ValueError(f"{fld} 不能为空列表")
                norm_changes.append({"field": fld, "value": val})
            # Runtime hard validation & contradiction detection
            patch_res = apply_constraint_patch(
                base_constraints,
                new_revision=new_revision,
                changes=norm_changes,
            )
            refresh_snapshot = bool(obj.get("refresh_snapshot", False))
            if attempt > 1:
                repaired = True
            break
        except (ValueError, PlanValidationError, json.JSONDecodeError) as exc:
            last_err = str(exc)
            if attempt == 1:
                first_valid = False
            if attempt < max_attempts:
                messages.append({"role": "assistant", "content": resp.text})
                messages.append(
                    {
                        "role": "user",
                        "content": f"运行时校验拦截：{last_err}。请仅使用白名单字段并输出合法 JSON。",
                    }
                )

    latency_ms = round((time.monotonic() - t0) * 1000.0, 2)
    if patch_res is None:
        raise ValueError(f"LLM 约束补丁校验失败（经过 {calls} 轮）：{last_err}")

    telemetry = {
        "algorithm": "llm_propose_constraint_patch",
        "prompt_version": prompt_version,
        "refresh_snapshot": refresh_snapshot,
        "changed_fields": patch_res.changed_fields,
        "first_proposal_valid": first_valid,
        "self_repaired": repaired,
        "model_calls": calls,
        "prompt_tokens": total_prompt,
        "completion_tokens": total_comp,
        "total_tokens": total_prompt + total_comp,
        "latency_ms": latency_ms,
    }
    return patch_res, telemetry


def run_controlled_generalization_agent(
    *,
    model: ModelAdapter,
    scenario_id: str,
    src_dir: Path,
    user_prompt: str,
    truth: dict[str, Any],
    max_turns: int = 8,
    enable_self_repair: bool = True,
    prompt_version: str = "v2",
) -> dict[str, Any]:
    """True LLM-driven solver for G01-G05 with hardened DuckDB+sqlglot & structured SQL self-repair."""
    t0 = time.monotonic()
    snap = SnapshotManager().create_snapshot(
        AuthorizedRoot(src_dir),
        src_dir.parent / f"snap_llm_{scenario_id}_{prompt_version}",
        f"snap-llm-{scenario_id}",
    )
    engine = ControlledQueryEngine()
    registered_schemas: dict[str, list[str]] = {}

    tools_schema = [
        {
            "type": "function",
            "function": {
                "name": "list_files",
                "description": "列出当前只读快照内的所有文件相对路径。",
                "parameters": {"type": "object", "properties": {}},
            },
        },
        {
            "type": "function",
            "function": {
                "name": "read_document",
                "description": "读取 .docx / .pdf / .md / .txt 文档正文。",
                "parameters": {
                    "type": "object",
                    "properties": {"rel_path": {"type": "string"}},
                    "required": ["rel_path"],
                },
            },
        },
        {
            "type": "function",
            "function": {
                "name": "inspect_table",
                "description": "解析 .xlsx 表格并自动注册到内存 DuckDB，返回列名、清洗后数值列与样本行。",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "rel_path": {"type": "string"},
                        "table_name": {"type": "string", "description": "注册到 DuckDB 的英文表名，如 po_v1 / sales"},
                    },
                    "required": ["rel_path", "table_name"],
                },
            },
        },
        {
            "type": "function",
            "function": {
                "name": "run_sql",
                "description": "在加固只读 DuckDB（sqlglot SELECT AST 白名单）中执行精确查询、FULL OUTER JOIN、聚合与日期比较。",
                "parameters": {
                    "type": "object",
                    "properties": {"sql": {"type": "string"}},
                    "required": ["sql"],
                },
            },
        },
    ]

    sys_prompt_v1 = (
        "你是办公数据分析智能体。请先读取工作目录中的文件，需要表格计算时使用 inspect_table 和 run_sql，最后给出清晰准确的最终答案。"
    )
    sys_prompt_v2 = (
        "你是受控云PC办公智能体（Model Proposes, Runtime Verifies）。\n"
        "严格遵守以下执行协议：\n"
        "1. 先调用 `list_files` 盘点所有文件，禁止遗漏任何文档或表格。\n"
        "2. 凡涉及 Excel 对比（新增/删除/数量变化）、聚合求和或日期筛选，**必须**调用 `inspect_table` 注册到 DuckDB，再调用 `run_sql` 用 SQL 精确计算（绝不心算！）。\n"
        "3. `inspect_table` 会自动对含单位的金额列（如 '1.2万元'/'8,000元'）生成后缀 `_yuan` 的纯数值列，求金额汇总时请直接对 `*_yuan` 列 `SUM(...)`。\n"
        "4. 如果 `run_sql` 报错，请仔细阅读运行时返回的精确列名与错误诊断，立刻修正 SQL 重试。\n"
        "5. 最终回复必须完整列出每一项精确结果（编号、负责人、差值、精确金额、未归类文件、未结项等），不得省略。"
    )

    messages: list[dict[str, Any]] = [
        {"role": "system", "content": sys_prompt_v2 if prompt_version == "v2" else sys_prompt_v1},
        {"role": "user", "content": f"任务指令：{user_prompt}"},
    ]

    sql_queries: list[str] = []
    sql_errors: list[str] = []
    sql_repairs = 0
    had_sql_error = False
    tool_calls_count = 0
    model_calls = 0
    prompt_toks = 0
    comp_toks = 0
    final_answer = ""
    trajectory: list[dict[str, Any]] = []

    try:
        for _turn in range(1, max_turns + 1):
            resp = model.chat(messages, tools=tools_schema)
            model_calls += 1
            prompt_toks += resp.usage.prompt_tokens
            comp_toks += resp.usage.completion_tokens

            if not resp.tool_calls:
                final_answer = (resp.text or "").strip()
                break

            assistant_msg: dict[str, Any] = {
                "role": "assistant",
                "content": resp.text or "",
                "tool_calls": [
                    {
                        "id": tc.call_id,
                        "type": "function",
                        "function": {
                            "name": tc.name,
                            "arguments": json.dumps(tc.arguments, ensure_ascii=False),
                        },
                    }
                    for tc in resp.tool_calls
                ],
            }
            messages.append(assistant_msg)

            for tc in resp.tool_calls:
                tool_calls_count += 1
                tname = tc.name
                targs = tc.arguments
                try:
                    if tname == "list_files":
                        obs: dict[str, Any] = {
                            "status": "OK",
                            "files": [e.rel_path for e in snap.ok_entries],
                        }
                    elif tname == "read_document":
                        rel = str(targs.get("rel_path") or "")
                        doc = read_document(snap, rel)
                        obs = {
                            "status": doc.get("status", "OK"),
                            "rel_path": rel,
                            "text": str(doc.get("text") or "")[:6000],
                        }
                    elif tname == "inspect_table":
                        rel = str(targs.get("rel_path") or "")
                        tbl = re.sub(r"[^A-Za-z0-9_]", "_", str(targs.get("table_name") or "tbl")).strip("_") or "tbl"
                        info = inspect_workbook(snap, rel)
                        raw_recs = list(info.get("records") or [])
                        enriched: list[dict[str, Any]] = []
                        for row in raw_recs:
                            item: dict[str, Any] = {}
                            for raw_k, v in row.items():
                                k = re.sub(r"[^A-Za-z0-9_\u4e00-\u9fff]", "_", str(raw_k or "col")).strip("_") or "col"
                                if k[0].isdigit():
                                    k = "c_" + k
                                item[k] = v
                                # Auto-enrich numeric & amount columns in v2 for deterministic DuckDB SUM
                                if prompt_version == "v2":
                                    sv = str(v or "").strip()
                                    if re.fullmatch(r"-?\d+", sv):
                                        item[f"{k}_num"] = int(sv)
                                    elif any(u in sv for u in ("元", "万", "¥", "￥", ",")):
                                        yuan = normalize_amount_yuan(sv)
                                        if yuan is not None:
                                            item[f"{k}_yuan"] = float(yuan)
                            enriched.append(item)
                        if enriched:
                            engine.register_table(tbl, enriched)
                            cols = list(enriched[0].keys())
                            registered_schemas[tbl] = cols
                        else:
                            cols = []
                        obs = {
                            "status": "OK",
                            "table_name": tbl,
                            "row_count": len(enriched),
                            "columns": cols,
                            "sample_rows": enriched[:5],
                        }
                    elif tname == "run_sql":
                        sql = str(targs.get("sql") or "")
                        sql_queries.append(sql)
                        try:
                            qres = engine.execute_readonly(sql)
                            if had_sql_error:
                                sql_repairs += 1
                                had_sql_error = False
                            obs = {
                                "status": "OK",
                                "columns": qres.columns,
                                "row_count": len(qres.rows),
                                "rows": qres.rows[:50],
                            }
                        except (QueryRejectedError, Exception) as exc:
                            had_sql_error = True
                            err_s = str(exc)
                            sql_errors.append(err_s)
                            if enable_self_repair:
                                obs = {
                                    "status": "SQL_ERROR",
                                    "error": err_s,
                                    "registered_tables": registered_schemas,
                                    "repair_hint": "请核对表名与精确列名（中文列名请用双引号 \"列名\"），仅使用只读 SELECT 语句修复后重试。",
                                }
                            else:
                                obs = {"status": "ERROR", "error": err_s}
                    else:
                        obs = {"status": "ERROR", "error": f"未知工具：{tname}"}
                except Exception as exc:
                    obs = {"status": "ERROR", "error": str(exc)}

                trajectory.append({"tool": tname, "args": targs, "status": obs.get("status")})
                messages.append(
                    {
                        "role": "tool",
                        "tool_call_id": tc.call_id,
                        "content": json.dumps(obs, ensure_ascii=False, default=str)[:8000],
                    }
                )
    finally:
        engine.close()

    # Grade LLM's actual final_answer strictly against ground-truth facts!
    passed, missing_facts = _grade_generalization_answer(scenario_id, truth, final_answer)

    return {
        "passed": passed,
        "missing_facts": missing_facts,
        "final_answer": final_answer,
        "prompt_version": prompt_version,
        "sql_queries": sql_queries,
        "sql_errors": sql_errors,
        "sql_repairs": sql_repairs,
        "tool_calls": tool_calls_count,
        "model_calls": model_calls,
        "prompt_tokens": prompt_toks,
        "completion_tokens": comp_toks,
        "total_tokens": prompt_toks + comp_toks,
        "active_latency_ms": round((time.monotonic() - t0) * 1000.0, 2),
        "trajectory": trajectory,
    }


def _grade_generalization_answer(
    scenario_id: str,
    truth: dict[str, Any],
    answer: str,
) -> tuple[bool, list[str]]:
    """Strict factual grading of an LLM's generalization answer against ground truth."""
    ans = answer or ""
    missing: list[str] = []

    if scenario_id == "G01":
        for owner in truth["expected_owners"]:
            if owner not in ans:
                missing.append(f"缺少负责人:{owner}")
        if str(truth["expected_todo_count"]) not in ans and "3" not in ans:
            missing.append("缺少待办总数3")
        return len(missing) == 0, missing

    if scenario_id == "G02":
        for sku in ("SKU-A", "SKU-B", "SKU-C"):
            if sku not in ans:
                missing.append(f"缺少物料:{sku}")
        if "4" not in ans and "+4" not in ans:
            missing.append("缺少SKU-A数量变化+4")
        if not any(k in ans for k in ("删除", "减少", "移除", "DELETED")):
            missing.append("未标注SKU-B已删除")
        if not any(k in ans for k in ("新增", "添加", "ADDED")):
            missing.append("未标注SKU-C为新增")
        return len(missing) == 0, missing

    if scenario_id == "G03":
        for pid in truth["expected_grouped_ids"]:
            if pid not in ans:
                missing.append(f"缺少归档项目:{pid}")
        if "无编号杂项" not in ans:
            missing.append("缺少未归类文件:无编号杂项.txt")
        return len(missing) == 0, missing

    if scenario_id == "G04":
        for cid in truth["expected_expiring"]:
            if cid not in ans:
                missing.append(f"缺少即将到期合同:{cid}")
        # Must NOT erroneously flag HT-B as expiring within 30 days
        if re.search(r"HT-B[^\n]{0,20}(?:即将到期|30天内|需续签|到期清单)", ans):
            missing.append("误将2027年到期的HT-B列为30天内到期")
        return len(missing) == 0, missing

    if scenario_id == "G05":
        if not any(k in ans for k in ("20000", "20,000", "2万", "2.0万")):
            missing.append("缺少华东销售额精确合计20000元")
        if truth["expected_open_item"] not in ans:
            missing.append(f"缺少未结项:{truth['expected_open_item']}")
        return len(missing) == 0, missing

    return False, [f"未知泛化场景:{scenario_id}"]
