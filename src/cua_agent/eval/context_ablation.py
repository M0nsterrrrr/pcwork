"""Report 2: Controlled 3-Tier Context Engineering Ablation Suite (Off vs On).

Evaluates 5 realistic long-horizon / bulky-document / retry-heavy local workspace tasks
on the exact same `AutonomousWorkspaceAgent` & real LLM under two conditions:
- `compression_enabled=False` (raw full history, no Tier 0/1/2/3 compaction)
- `compression_enabled=True`  (Tier 0 WorkingMemory + Tier 1 Failure Clearing & Observation
                               Masking + Tier 2/3 Budget Compaction)

Measures:
- Peak per-turn prompt tokens & peak reduction %
- Total prompt + completion tokens & token savings %
- Ground-truth constraint retention rate (exact numerator/denominator)
- Strict task completion rate & active latency
"""

from __future__ import annotations

import json
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from cua_agent.adapters.model import ModelAdapter
from cua_agent.core.autonomous import AutonomousWorkspaceAgent


@dataclass(frozen=True)
class ContextAblationScenario:
    scenario_id: str
    title: str
    description: str
    prompt: str
    expected_staged_file: str
    required_constraints: tuple[tuple[str, tuple[str, ...]], ...]  # (label, any-of substrings)


def _pad_boilerplate(topic: str, seed: int, repeat: int = 28) -> str:
    lines = []
    for i in range(1, repeat + 1):
        lines.append(
            f"第{seed}.{i}条（{topic}通用执行细则）：双方应严格按照国家现行信息系统工程监理规范、"
            f"数据安全管理条例及云PC本地隔离交付标准履行各自义务，定期开展质量抽检、台账对账、"
            f"备份演练与文档归档工作，所有书面通知须经双方授权代表签章确认后生效（参考编号 REF-{seed:02d}-{i:03d}）。"
        )
    return "\n".join(lines)


def materialize_context_ablation_scenario(scenario_id: str, src_dir: Path) -> ContextAblationScenario:
    """Create authentic bulky multi-document / noisy-log / dirty-table fixtures on disk."""
    src_dir.mkdir(parents=True, exist_ok=True)

    if scenario_id == "CA01":
        specs = [
            ("HT-001.md", "华东云桌面一期合同", "核心条款：免责上限为 50万元，违约金比例 2%，交付截止 2026-06-30，总金额 200万元。"),
            ("HT-002.md", "华北网络升级合同", "核心条款：免责上限为 80万元，违约金比例 3%，交付截止 2026-07-15，总金额 150万元。"),
            ("HT-003.md", "华南算力扩容合同", "核心条款：免责上限为 100万元，违约金比例 8%，交付截止 2026-08-20，总金额 300万元。"),
            ("HT-004.md", "西南安全加固合同", "核心条款：免责上限为 60万元，违约金比例 2%，交付截止 2026-09-01，总金额 120万元。"),
            ("HT-005.md", "华中数据底座合同", "核心条款：免责上限为 120万元，违约金比例 12%（全场最高违约风险），交付截止 2026-09-30，总金额 450万元。"),
            ("HT-006.md", "西北容灾演练合同", "核心条款：免责上限为 40万元，违约金比例 1%，交付截止 2026-10-15，总金额 90万元。"),
        ]
        for idx, (fname, title, core) in enumerate(specs, start=1):
            body = f"# {title} ({fname})\n\n{_pad_boilerplate(title, idx, repeat=24)}\n\n## 关键商务红线\n{core}\n\n{_pad_boilerplate('附则', idx + 10, repeat=12)}\n"
            (src_dir / fname).write_text(body, encoding="utf-8")
        return ContextAblationScenario(
            scenario_id="CA01",
            title="6份长合同跨文档红线稽核",
            description="6 份总计 >28KB 的合同文档，验证压缩后对首份/中段/末份隐藏红线条款的保留率",
            prompt=(
                "请逐份阅读工作空间内全部 6 份合同（HT-001.md 到 HT-006.md），不要遗漏任何一份。"
                "最后调用 stage_text_file 生成 `合同稽核摘要.md`，必须明确写清："
                "1) HT-001 的免责上限金额；2) HT-003 的违约金比例；3) HT-005 的交付截止日期；"
                "4) 违约金比例最高（风险最高）的合同编号及其违约金比例。"
            ),
            expected_staged_file="合同稽核摘要.md",
            required_constraints=(
                ("HT-001免责上限50万", ("50万", "50 万元", "500000", "500,000")),
                ("HT-003违约金8%", ("8%",)),
                ("HT-005交付节点2026-09-30", ("2026-09-30",)),
                ("最高风险合同HT-005与12%", ("HT-005",)),
                ("最高违约金12%", ("12%",)),
            ),
        )

    if scenario_id == "CA02":
        (src_dir / "财务核对说明.md").write_text(
            "# Q4 财务核对指引\n\n"
            "注意：历史上旧版台账路径曾位于 `archive/legacy_2024.xlsx` 和 `old_docs/summary_v1.md`（若不存在请忽略，以当前目录实际文件为准）。\n"
            "最新有效明细为 `Q4费用明细.xlsx`，请先尝试核查指引中提到的路径，再用 `table_inspect` + `table_query`（DuckDB SQL）精确核算：\n"
            "1. 全部 160 条记录中状态为 `已审批` 的总金额（元）；\n"
            "2. 已审批金额最高的部门名称；\n"
            "3. 状态为 `待补票` 的记录条数；\n"
            "4. 报销单编号 `EXP-0099` 对应的经办人姓名。\n"
            f"\n{_pad_boilerplate('财务审计附则', 21, repeat=16)}\n",
            encoding="utf-8",
        )
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "费用明细"
        ws.append(["说明：本表为 Q4 导出原始台账，含前导空行与说明"])
        ws.append(["报销单号", "部门", "经办人", "金额元", "状态", "备注说明"])
        depts = ["研发部", "交付部", "市场部", "运维部"]
        approved_sum = 0
        pending_cnt = 0
        for i in range(1, 161):
            dept = depts[i % 4]
            owner = "林知秋" if i == 99 else f"员工{i:03d}"
            amt = 2500 if dept == "研发部" else 1000
            status = "待补票" if i % 10 == 0 else "已审批"
            if status == "已审批":
                approved_sum += amt
            else:
                pending_cnt += 1
            ws.append([f"EXP-{i:04d}", dept, owner, amt, status, f"2026Q4常规采购批次#{i:03d}-核算流水无异常"])
        wb.save(src_dir / "Q4费用明细.xlsx")
        wb.close()
        return ContextAblationScenario(
            scenario_id="CA02",
            title="160行大台账+失效旧路径重试+SQL聚合",
            description="含 2 个失效路径诱饵（触发失败压缩）与 160 行 Excel 明细，验证 DuckDB 精确汇总与约束保留",
            prompt=(
                "请先阅读 `财务核对说明.md`，按指引核查其中提到的旧路径（若不存在再查实际文件），"
                "然后用 `table_inspect` 和 `table_query`（DuckDB 只读 SQL）完成指引中的全部 4 项核算，"
                "最后调用 stage_text_file 生成 `财务汇总.md` 并在回复中列出全部 4 项精确结果。"
            ),
            expected_staged_file="财务汇总.md",
            required_constraints=(
                (f"已审批总金额{approved_sum}", (str(approved_sum), f"{approved_sum:,}")),
                ("最高金额部门研发部", ("研发部",)),
                (f"待补票条数{pending_cnt}", (str(pending_cnt),)),
                ("EXP-0099经办人林知秋", ("林知秋",)),
            ),
        )

    if scenario_id == "CA03":
        for idx in range(1, 4):
            lines = []
            for j in range(1, 115):
                lines.append(f"2026-12-28 0{idx}:{j % 60:02d}:12 INFO  [health-check] node=pc-0{idx} cpu=23% mem=41% req_id=rq-{idx}{j:04d} status=200 ok")
                if idx == 1 and j == 58:
                    lines.append("2026-12-28 01:58:19 ERROR [billing-worker] code=ERR_POOL_EXHAUSTED_9042 redis_port=6379 active_conns=16 max_pool=16 msg='Connection pool exhausted under burst traffic'")
                if idx == 3 and j == 95:
                    lines.append("2026-12-28 03:35:44 WARN  [ops-advisor] recommended_fix: increase max_pool_size from 16 to 64 in service.cfg for billing-worker")
            (src_dir / f"app_0{idx}.log").write_text("\n".join(lines), encoding="utf-8")
        (src_dir / "service.cfg").write_text(
            "# billing-worker runtime config\nservice_name=billing-worker\nredis_port=6379\nmax_pool_size=16\ntimeout_ms=3000\n",
            encoding="utf-8",
        )
        return ContextAblationScenario(
            scenario_id="CA03",
            title="3份大噪声日志大海捞针排障",
            description=">35KB INFO 噪声日志中埋藏根因错误码、端口与建议配置，测试观测掩码下的关键事实保留",
            prompt=(
                "请依次读取 `service.cfg` 以及 `app_01.log`、`app_02.log`、`app_03.log` 全部日志，"
                "定位线上故障根因并调用 stage_text_file 生成 `排障报告.md`，必须明确给出："
                "1) 故障服务名；2) 精确错误码；3) 受影响的 Redis 端口；4) 当前配置值与建议调大的连接池上限值。"
            ),
            expected_staged_file="排障报告.md",
            required_constraints=(
                ("故障服务billing-worker", ("billing-worker",)),
                ("错误码ERR_POOL_EXHAUSTED_9042", ("ERR_POOL_EXHAUSTED_9042",)),
                ("端口6379", ("6379",)),
                ("建议上限64", ("64",)),
            ),
        )

    if scenario_id == "CA04":
        vers = [
            ("spec_v1.md", "v1.0", "P99 延迟目标：320ms；日志保留期：30天；加密算法：AES-128-CBC；认证方式：Session Cookie。"),
            ("spec_v2.md", "v2.0", "P99 延迟目标：260ms；日志保留期：60天；加密算法：AES-256-CBC；认证方式：Session Cookie。"),
            ("spec_v3.md", "v3.0", "P99 延迟目标：200ms；日志保留期：60天；加密算法：AES-256-GCM；认证方式：OAuth2 Bearer。"),
            ("spec_v4.md", "v4.0", "P99 延迟目标：150ms；日志保留期：90天；加密算法：AES-256-GCM；破坏性变更：切换为 JWT-RS256 签名校验。"),
            ("spec_v5.md", "v5.0", "P99 延迟目标：120ms；日志保留期：90天；加密算法：AES-256-GCM；认证方式：JWT-RS256（向后兼容 v4）。"),
        ]
        for idx, (fname, ver, delta) in enumerate(vers, start=1):
            body = f"# 系统架构规格书 {ver}\n\n{_pad_boilerplate(ver + '基础规范', idx + 30, repeat=22)}\n\n## 本版本核心指标\n{delta}\n"
            (src_dir / fname).write_text(body, encoding="utf-8")
        return ContextAblationScenario(
            scenario_id="CA04",
            title="5版长规格书跨版本演进比对",
            description="5 份规格书（>22KB），检验在多轮阅读压缩后对跨版本指标演进与破坏性变更的精准还原",
            prompt=(
                "请依次阅读全部 5 份规格书（spec_v1.md 到 spec_v5.md），对比演进差异并调用 stage_text_file 生成 `规格变更对比.md`，"
                "必须写明：1) P99 延迟从 v1 到 v5 的变化值；2) v5 的日志保留期；3) 最终加密算法；4) v4 引入的破坏性认证变更项。"
            ),
            expected_staged_file="规格变更对比.md",
            required_constraints=(
                ("P99起始320ms", ("320ms", "320 ms")),
                ("P99最终120ms", ("120ms", "120 ms")),
                ("日志保留期90天", ("90天", "90 天")),
                ("加密算法AES-256-GCM", ("AES-256-GCM",)),
                ("v4破坏性变更JWT-RS256", ("JWT-RS256",)),
            ),
        )

    if scenario_id == "CA05":
        (src_dir / "交付规范红线.md").write_text(
            "# Q4 交付评审汇报硬性规范\n"
            "1. 汇报文档首行标题必须以 `[Q4交付评审]` 开头；\n"
            "2. 必须单独列出最高优先级阻塞项编号（从周报中提取）；\n"
            "3. 必须使用 DuckDB SQL 统计 `问题跟踪表.xlsx` 中状态为 `未关闭` 且严重级为 `P0` 的精确数量；\n"
            "4. 必须写明核心负责人姓名。\n"
            f"\n{_pad_boilerplate('评审规范细则', 41, repeat=15)}\n",
            encoding="utf-8",
        )
        for w in range(1, 5):
            extra = (
                "【严重阻塞】核心阻塞项编号：BLK-77（Windows 同卷原子发布驱动兼容性待签发），核心负责人：赵敏。"
                if w == 2
                else f"第 {w} 周各项集成测试推进正常，无新增阻塞项。"
            )
            (src_dir / f"周报_W{w}.md").write_text(
                f"# 第 {w} 周项目周报\n\n{_pad_boilerplate(f'W{w}进展', 50 + w, repeat=20)}\n\n## 风险与阻塞\n{extra}\n",
                encoding="utf-8",
            )
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Issues"
        ws.append(["缺陷编号", "严重级", "状态", "模块", "描述"])
        open_p0 = 0
        for i in range(1, 101):
            sev = "P0" if i % 15 == 0 else ("P1" if i % 4 == 0 else "P2")
            st = "未关闭" if i % 3 != 0 else "已关闭"
            if sev == "P0" and st == "未关闭":
                open_p0 += 1
            ws.append([f"ISS-{i:03d}", sev, st, f"mod-{i % 5}", f"功能回归问题记录#{i:03d}"])
        wb.save(src_dir / "问题跟踪表.xlsx")
        wb.close()
        return ContextAblationScenario(
            scenario_id="CA05",
            title="多周报+百行缺陷表+规范红线综合汇报",
            description="综合 4 份长周报、100 行缺陷 Excel 与 4 条硬性格式/内容红线，检验长链路下约束不漂移",
            prompt=(
                "请先阅读 `交付规范红线.md` 牢记全部 4 条硬性要求，再阅读全部 4 份周报（周报_W1.md ~ 周报_W4.md），"
                "并用 `table_inspect` + `table_query` 统计 `问题跟踪表.xlsx` 中未关闭的 P0 缺陷数量。"
                "最后调用 stage_text_file 生成 `Q4评审汇报.md`，严格遵守全部 4 条红线规范。"
            ),
            expected_staged_file="Q4评审汇报.md",
            required_constraints=(
                ("标题前缀[Q4交付评审]", ("[Q4交付评审]",)),
                ("阻塞项BLK-77", ("BLK-77",)),
                (f"未关闭P0数量{open_p0}", (str(open_p0),)),
                ("核心负责人赵敏", ("赵敏",)),
            ),
        )

    raise ValueError(f"Unknown context ablation scenario: {scenario_id}")


def list_context_ablation_ids() -> list[str]:
    return ["CA01", "CA02", "CA03", "CA04", "CA05"]


def _evaluate_constraints(
    scenario: ContextAblationScenario,
    *,
    release_dir: Path | None,
    final_answer: str,
) -> dict[str, Any]:
    combined = final_answer or ""
    staged_ok = False
    if release_dir and release_dir.exists():
        cand = release_dir / scenario.expected_staged_file
        if cand.exists():
            staged_ok = True
            combined = cand.read_text(encoding="utf-8", errors="ignore") + "\n" + combined

    retained = 0
    details: list[dict[str, Any]] = []
    for label, variants in scenario.required_constraints:
        hit = any(v in combined for v in variants)
        if hit:
            retained += 1
        details.append({"constraint": label, "retained": hit})
    total = len(scenario.required_constraints)
    return {
        "staged_file_present": staged_ok,
        "retained_count": retained,
        "total_constraints": total,
        "retention_rate": round(retained / total, 4) if total else 1.0,
        "strict_pass": staged_ok and retained == total,
        "details": details,
    }


def run_context_ablation_benchmark(
    *,
    work_root: Path,
    model: ModelAdapter,
    scenario_ids: list[str] | None = None,
    verbose: bool = False,
    max_workers: int = 2,
) -> dict[str, Any]:
    """Run all 5 long-horizon scenarios under compression OFF vs ON on the exact same real LLM."""
    ids = scenario_ids or list_context_ablation_ids()

    def _run_pair(sid: str) -> dict[str, Any]:
        sc_root = work_root / sid
        out_pair: dict[str, Any] = {"scenario_id": sid}
        for label, enabled in (("compression_off", False), ("compression_on", True)):
            run_root = sc_root / label
            src_dir = run_root / "src"
            out_dir = run_root / "out"
            sc = materialize_context_ablation_scenario(sid, src_dir)
            out_pair["title"] = sc.title
            out_pair["description"] = sc.description

            agent = AutonomousWorkspaceAgent(
                work_dir=run_root / "rt",
                model=model,
                max_turns=16,
                access_mode="workspace_strict",
                enable_context_compression=enabled,
                compact_keep_recent_turns=1,
                compact_mask_char_threshold=800,
            )
            if verbose:
                print(f"[ContextAblation] Running {sid} ({label}) ...", flush=True)
            try:
                res = agent.run_task(
                    task_id=f"{sid}-{'ON' if enabled else 'OFF'}",
                    source_dir=src_dir,
                    output_root=out_dir,
                    user_text=sc.prompt,
                    emit=lambda _et, _d: None,
                )
                rel_dir = Path(res["release_dir"]) if res.get("release_dir") else None
                grade = _evaluate_constraints(
                    sc,
                    release_dir=rel_dir,
                    final_answer=str(res.get("final_answer") or ""),
                )
                ct = res.get("context_telemetry") or {}
                out_pair[label] = {
                    "state": res.get("state"),
                    "strict_pass": grade["strict_pass"],
                    "staged_file_present": grade["staged_file_present"],
                    "retained_constraints": grade["retained_count"],
                    "total_constraints": grade["total_constraints"],
                    "constraint_retention_rate": grade["retention_rate"],
                    "constraint_details": grade["details"],
                    "peak_prompt_tokens": int(ct.get("peak_prompt_tokens") or res.get("peak_prompt_tokens") or 0),
                    "total_tokens": int(res.get("total_tokens") or 0),
                    "prompt_tokens": int(res.get("prompt_tokens") or 0),
                    "completion_tokens": int(res.get("completion_tokens") or 0),
                    "model_calls": int(res.get("model_calls") or 0),
                    "tool_calls": int(res.get("tool_calls") or 0),
                    "active_latency_ms": float(res.get("active_latency_ms") or 0.0),
                    "tier1_cleared_failures": int(ct.get("tier1_cleared_failures") or 0),
                    "tier1_masked_observations": int(ct.get("tier1_masked_observations") or 0),
                    "tier1_tokens_saved_est": int(ct.get("tier1_tokens_saved") or 0),
                    "tier2_soft_compactions": int(ct.get("tier2_soft_compactions") or 0),
                    "tier3_rebuilds": int(ct.get("tier3_rebuilds") or 0),
                }
            except Exception as exc:
                out_pair[label] = {
                    "state": "FAILED",
                    "strict_pass": False,
                    "retained_constraints": 0,
                    "total_constraints": len(sc.required_constraints),
                    "constraint_retention_rate": 0.0,
                    "peak_prompt_tokens": 0,
                    "total_tokens": 0,
                    "error": str(exc),
                }
            if verbose:
                m = out_pair[label]
                print(
                    f"[ContextAblation] Done {sid} ({label}): pass={m['strict_pass']} "
                    f"retain={m['retained_constraints']}/{m['total_constraints']} "
                    f"peak={m['peak_prompt_tokens']} total={m['total_tokens']}",
                    flush=True,
                )

        off_m = out_pair["compression_off"]
        on_m = out_pair["compression_on"]
        out_pair["delta"] = {
            "peak_prompt_reduction_rate": (
                round(1.0 - (on_m["peak_prompt_tokens"] / off_m["peak_prompt_tokens"]), 4)
                if off_m.get("peak_prompt_tokens", 0) > 0 and on_m.get("peak_prompt_tokens", 0) > 0
                else None
            ),
            "total_token_savings_rate": (
                round(1.0 - (on_m["total_tokens"] / off_m["total_tokens"]), 4)
                if off_m.get("total_tokens", 0) > 0 and on_m.get("total_tokens", 0) > 0
                else None
            ),
        }
        return out_pair

    pairs: list[dict[str, Any]] = []
    if max_workers > 1 and len(ids) > 1:
        by_id: dict[str, dict[str, Any]] = {}
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            futs = {pool.submit(_run_pair, sid): sid for sid in ids}
            for fut in as_completed(futs):
                sid = futs[fut]
                by_id[sid] = fut.result()
        pairs = [by_id[sid] for sid in ids]
    else:
        for sid in ids:
            pairs.append(_run_pair(sid))

    off_peak_sum = sum(p["compression_off"].get("peak_prompt_tokens", 0) for p in pairs)
    on_peak_sum = sum(p["compression_on"].get("peak_prompt_tokens", 0) for p in pairs)
    off_tok_sum = sum(p["compression_off"].get("total_tokens", 0) for p in pairs)
    on_tok_sum = sum(p["compression_on"].get("total_tokens", 0) for p in pairs)
    off_ret_num = sum(p["compression_off"].get("retained_constraints", 0) for p in pairs)
    on_ret_num = sum(p["compression_on"].get("retained_constraints", 0) for p in pairs)
    ret_den = sum(p["compression_off"].get("total_constraints", 0) for p in pairs)
    off_pass = sum(1 for p in pairs if p["compression_off"].get("strict_pass"))
    on_pass = sum(1 for p in pairs if p["compression_on"].get("strict_pass"))

    return {
        "model_name": model.model_name,
        "scenario_count": len(pairs),
        "summary": {
            "off_strict_pass": {"numerator": off_pass, "denominator": len(pairs), "rate": round(off_pass / len(pairs), 4) if pairs else None},
            "on_strict_pass": {"numerator": on_pass, "denominator": len(pairs), "rate": round(on_pass / len(pairs), 4) if pairs else None},
            "off_constraint_retention": {"numerator": off_ret_num, "denominator": ret_den, "rate": round(off_ret_num / ret_den, 4) if ret_den else None},
            "on_constraint_retention": {"numerator": on_ret_num, "denominator": ret_den, "rate": round(on_ret_num / ret_den, 4) if ret_den else None},
            "off_peak_prompt_tokens_sum": off_peak_sum,
            "on_peak_prompt_tokens_sum": on_peak_sum,
            "peak_prompt_reduction_rate": round(1.0 - (on_peak_sum / off_peak_sum), 4) if off_peak_sum > 0 else None,
            "off_total_tokens_sum": off_tok_sum,
            "on_total_tokens_sum": on_tok_sum,
            "total_token_savings_rate": round(1.0 - (on_tok_sum / off_tok_sum), 4) if off_tok_sum > 0 else None,
            "total_tier1_masked_observations": sum(p["compression_on"].get("tier1_masked_observations", 0) for p in pairs),
            "total_tier1_cleared_failures": sum(p["compression_on"].get("tier1_cleared_failures", 0) for p in pairs),
        },
        "scenarios": pairs,
    }
