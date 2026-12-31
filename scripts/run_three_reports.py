"""Run all 3 authentic real-LLM evaluation reports (Report 1, Report 2, Report 3) and save JSON outputs."""

from __future__ import annotations

import json
import sys
import time
from pathlib import Path

from cua_agent.adapters.model import ModelConfig, OpenAICompatibleAdapter
from cua_agent.eval.context_ablation import run_context_ablation_benchmark
from cua_agent.eval.failure_analysis import analyze_failures_and_recovery
from cua_agent.eval.runner import run_full_mvp_benchmark


def main() -> int:
    proj_root = Path(__file__).resolve().parents[1]
    out_dir = proj_root / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)
    work_root = proj_root / ".cua_eval_runs" / f"run_{int(time.time())}"

    cfg = ModelConfig.from_env(proj_root / ".env")
    if not cfg.api_key:
        print("ERROR: CUA_API_KEY not found in .env!", file=sys.stderr)
        return 1
    model = OpenAICompatibleAdapter(cfg)
    print(f"=== Running 3-Report Real-LLM Evaluation on model: {cfg.model} ===", flush=True)

    # 1a. Report 1 (v1 before algorithmic tuning: minimal prompt, SQL/Constraint self-repair OFF, Group B only)
    print("\n--- [1/3] Running Group B v1 (minimal prompt, self-repair OFF) for authentic v1->v2 recovery ---", flush=True)
    rep_b_v1 = run_full_mvp_benchmark(
        work_root=work_root / "report1_b_v1",
        model=model,
        run_group_a=False,
        verbose=True,
        max_workers=4,
        prompt_version="v1",
        enable_self_repair=False,
    )
    (out_dir / "report1_group_b_v1.json").write_text(
        json.dumps(rep_b_v1, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("Group B v1 summary:", json.dumps(rep_b_v1["summary"]["all_25"], ensure_ascii=False), flush=True)

    # 1b. Report 1 (Full v2: Group A Baseline vs Group B v2 + B-full + 3 Fault Drills)
    print("\n--- [2/3] Running Full 25-Scenario Benchmark (Group A vs Group B v2 vs B-full + 3 Fault Drills) ---", flush=True)
    rep_v2 = run_full_mvp_benchmark(
        work_root=work_root / "report1_full_v2",
        model=model,
        run_group_a=True,
        verbose=True,
        max_workers=4,
        prompt_version="v2",
        enable_self_repair=True,
    )
    (out_dir / "report1_full_v2.json").write_text(
        json.dumps(rep_v2, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    # Also refresh canonical eval_real_llm_qwen4max.json so Web UI modal shows the upgraded LLM-driven benchmark
    (out_dir / "eval_real_llm_qwen4max.json").write_text(
        json.dumps(rep_v2, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("Group A all_25:", json.dumps(rep_v2["summary"]["group_a_all_25"], ensure_ascii=False), flush=True)
    print("Group B v2 all_25:", json.dumps(rep_v2["summary"]["all_25"], ensure_ascii=False), flush=True)
    print("B vs B-full:", json.dumps(rep_v2["summary"]["multi_turn_ablation_b_vs_bfull"], ensure_ascii=False), flush=True)

    # 2. Report 2 (Context Engineering 3-Tier Compression Ablation: OFF vs ON on 5 long-horizon scenarios)
    print("\n--- [3/3] Running Context Engineering Ablation (5 Long-Horizon Scenarios: OFF vs ON) ---", flush=True)
    rep_ctx = run_context_ablation_benchmark(
        work_root=work_root / "report2_context_ablation",
        model=model,
        verbose=True,
        max_workers=2,
    )
    (out_dir / "report2_context_ablation.json").write_text(
        json.dumps(rep_ctx, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("Context Ablation summary:", json.dumps(rep_ctx["summary"], ensure_ascii=False), flush=True)

    # 3. Report 3 (Automated Failure Trajectory Attribution & Iterative Recovery)
    rep_fail = analyze_failures_and_recovery(
        group_a_records=rep_v2["scenarios_group_a"],
        group_b_v1_records=rep_b_v1["scenarios_group_b"],
        group_b_v2_records=rep_v2["scenarios_group_b"],
    )
    (out_dir / "report3_failure_attribution.json").write_text(
        json.dumps(rep_fail, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print("\n=== ALL 3 REAL-LLM REPORTS COMPLETED ===", flush=True)
    print("Recovered A -> B v2:", rep_fail["recovered_from_group_a_to_b_v2"]["count"], flush=True)
    print("Recovered B v1 -> B v2:", rep_fail["recovered_from_b_v1_to_b_v2"]["count"], flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
