"""Run Context Engineering Ablation v2 (Salience-Preserving Extractive Masking + Anti-Thrash Pinning)
and merge 3-way comparison (OFF vs Naive v1 vs Salience v2) into outputs/report2_context_ablation.json.
"""

from __future__ import annotations

import json
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any

from cua_agent.adapters.model import ModelConfig, OpenAICompatibleAdapter
from cua_agent.core.autonomous import AutonomousWorkspaceAgent
from cua_agent.eval.context_ablation import (
    _evaluate_constraints,
    list_context_ablation_ids,
    materialize_context_ablation_scenario,
)


def main() -> int:
    root = Path(__file__).resolve().parents[1]
    v1 = json.loads((root / "outputs/report2_context_ablation_v1_naive.json").read_text(encoding="utf-8"))
    model = OpenAICompatibleAdapter(ModelConfig.from_env(root / ".env"))
    wroot = root / ".cua_eval_runs" / f"ctx_v2_{int(time.time())}"
    ids = list_context_ablation_ids()

    def _run_v2(sid: str) -> tuple[str, dict[str, Any]]:
        sc_dir = wroot / sid / "src"
        out_dir = wroot / sid / "out"
        sc = materialize_context_ablation_scenario(sid, sc_dir)
        print(f"[ContextV2] Running {sid} ({sc.title}) ...", flush=True)
        ag = AutonomousWorkspaceAgent(
            work_dir=wroot / sid / "rt",
            model=model,
            max_turns=16,
            access_mode="workspace_strict",
            enable_context_compression=True,
            compact_keep_recent_turns=1,
            compact_mask_char_threshold=800,
        )
        res = ag.run_task(
            task_id=f"{sid}-V2",
            source_dir=sc_dir,
            output_root=out_dir,
            user_text=sc.prompt,
            emit=lambda _e, _d: None,
        )
        grade = _evaluate_constraints(
            sc,
            release_dir=Path(res["release_dir"]) if res.get("release_dir") else None,
            final_answer=str(res.get("final_answer") or ""),
        )
        ct = res.get("context_telemetry") or {}
        m = {
            "state": res.get("state"),
            "strict_pass": grade["strict_pass"],
            "staged_file_present": grade["staged_file_present"],
            "retained_constraints": grade["retained_count"],
            "total_constraints": grade["total_constraints"],
            "constraint_retention_rate": grade["retention_rate"],
            "constraint_details": grade["details"],
            "peak_prompt_tokens": int(ct.get("peak_prompt_tokens") or 0),
            "total_tokens": int(res.get("total_tokens") or 0),
            "prompt_tokens": int(res.get("prompt_tokens") or 0),
            "completion_tokens": int(res.get("completion_tokens") or 0),
            "model_calls": int(res.get("model_calls") or 0),
            "tool_calls": int(res.get("tool_calls") or 0),
            "active_latency_ms": float(res.get("active_latency_ms") or 0.0),
            "tier1_cleared_failures": int(ct.get("tier1_cleared_failures") or 0),
            "tier1_masked_observations": int(ct.get("tier1_masked_observations") or 0),
            "tier1_tokens_saved_est": int(ct.get("tier1_tokens_saved") or 0),
        }
        print(
            f"[ContextV2] Done {sid}: pass={m['strict_pass']} retain={m['retained_constraints']}/{m['total_constraints']} "
            f"peak={m['peak_prompt_tokens']} total={m['total_tokens']} calls={m['model_calls']}",
            flush=True,
        )
        return sid, m

    with ThreadPoolExecutor(max_workers=3) as pool:
        v2_map = dict(pool.map(_run_v2, ids))

    merged_sc = []
    for sc in v1["scenarios"]:
        sid = sc["scenario_id"]
        off = sc["compression_off"]
        naive = sc["compression_on"]
        v2 = v2_map[sid]
        merged_sc.append(
            {
                "scenario_id": sid,
                "title": sc["title"],
                "description": sc["description"],
                "compression_off": off,
                "compression_v1_naive": naive,
                "compression_v2_salience": v2,
                "delta_v2_vs_off": {
                    "peak_prompt_reduction_rate": round(1 - v2["peak_prompt_tokens"] / off["peak_prompt_tokens"], 4)
                    if off["peak_prompt_tokens"]
                    else None,
                    "total_token_savings_rate": round(1 - v2["total_tokens"] / off["total_tokens"], 4)
                    if off["total_tokens"]
                    else None,
                },
            }
        )

    off_pk = sum(x["compression_off"]["peak_prompt_tokens"] for x in merged_sc)
    v2_pk = sum(x["compression_v2_salience"]["peak_prompt_tokens"] for x in merged_sc)
    off_tk = sum(x["compression_off"]["total_tokens"] for x in merged_sc)
    v2_tk = sum(x["compression_v2_salience"]["total_tokens"] for x in merged_sc)
    v2_pass = sum(1 for x in merged_sc if x["compression_v2_salience"]["strict_pass"])
    v2_ret = sum(x["compression_v2_salience"]["retained_constraints"] for x in merged_sc)
    ret_den = sum(x["compression_off"]["total_constraints"] for x in merged_sc)

    out = {
        "model_name": model.model_name,
        "scenario_count": len(merged_sc),
        "summary_v1_naive": v1["summary"],
        "summary_v2_salience": {
            "strict_pass": {"numerator": v2_pass, "denominator": len(merged_sc), "rate": round(v2_pass / len(merged_sc), 4)},
            "constraint_retention": {"numerator": v2_ret, "denominator": ret_den, "rate": round(v2_ret / ret_den, 4)},
            "off_peak_prompt_tokens_sum": off_pk,
            "v2_peak_prompt_tokens_sum": v2_pk,
            "peak_prompt_reduction_rate": round(1 - v2_pk / off_pk, 4),
            "off_total_tokens_sum": off_tk,
            "v2_total_tokens_sum": v2_tk,
            "total_token_savings_rate": round(1 - v2_tk / off_tk, 4),
            "total_tier1_masked_observations": sum(x["compression_v2_salience"]["tier1_masked_observations"] for x in merged_sc),
            "total_tier1_cleared_failures": sum(x["compression_v2_salience"]["tier1_cleared_failures"] for x in merged_sc),
        },
        "scenarios": merged_sc,
    }
    (root / "outputs/report2_context_ablation.json").write_text(
        json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("V2 SUMMARY:", json.dumps(out["summary_v2_salience"], ensure_ascii=False), flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
