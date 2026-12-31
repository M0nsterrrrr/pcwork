"""Pure Python CLI for the Cloud PC Office Agent MVP (replaces web workbench & HTTP API)."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

from cua_agent.adapters.model import ModelConfig, OpenAICompatibleAdapter
from cua_agent.core.runtime import AgentRuntime


def _build_runtime(work_dir: Path, *, use_llm: bool, enable_cache: bool = True) -> AgentRuntime:
    model = None
    if use_llm:
        cfg = ModelConfig.from_env()
        model = OpenAICompatibleAdapter(cfg)
    return AgentRuntime(work_dir=work_dir, model=model, enable_cache=enable_cache)


def _print_json(obj: Any) -> None:
    print(json.dumps(obj, ensure_ascii=False, indent=2))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="cua",
        description="Cloud PC Office Agent MVP CLI (create, revise, answer, status, recover, cancel, eval).",
    )
    parser.add_argument(
        "--work-dir",
        type=Path,
        default=Path(".cua_runtime"),
        help="Local private runtime state/snapshot/artifact directory.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # run
    p_run = sub.add_parser("run", help="Create a new task (r1) and run through verify & publish.")
    p_run.add_argument("--task-id", required=True)
    p_run.add_argument("--source", type=Path, required=True, help="Authorized read-only source directory.")
    p_run.add_argument("--output", type=Path, required=True, help="Authorized output root directory.")
    p_run.add_argument("--text", required=True, help="Natural language task instruction.")
    p_run.add_argument("--use-llm", action="store_true", help="Invoke real LLM configured in .env.")
    p_run.add_argument("--no-cache", action="store_true", help="Disable lineage cache (Group B-full mode).")

    # revise
    p_rev = sub.add_parser("revise", help="Submit a follow-up revision (r2/r3) on an existing task.")
    p_rev.add_argument("--task-id", required=True)
    p_rev.add_argument("--text", required=True, help="Follow-up modification instruction.")
    p_rev.add_argument("--refresh-snapshot", action="store_true", help="Force re-snapshotting source dir.")
    p_rev.add_argument("--use-llm", action="store_true")
    p_rev.add_argument("--no-cache", action="store_true")

    # answer
    p_ans = sub.add_parser("answer", help="Answer a WAITING_INPUT clarification question and resume.")
    p_ans.add_argument("--task-id", required=True)
    p_ans.add_argument("--question-id", required=True)
    p_ans.add_argument("--choice", required=True)
    p_ans.add_argument("--use-llm", action="store_true")

    # status
    p_st = sub.add_parser("status", help="Inspect task state, active revision, constraints, and uncertain effects.")
    p_st.add_argument("--task-id", required=True)

    # recover
    p_rec = sub.add_parser("recover", help="Run crash reconciliation on any uncertain publish effects.")
    p_rec.add_argument("--task-id", required=True)

    # cancel
    p_can = sub.add_parser("cancel", help="Cancel active task and bump execution_epoch.")
    p_can.add_argument("--task-id", required=True)

    # eval
    p_ev = sub.add_parser("eval", help="Run the 25-scenario benchmark (A / B / B-full) + 3 core fault drills.")
    p_ev.add_argument("--output-report", type=Path, default=Path("outputs/eval_report.json"))
    p_ev.add_argument("--use-llm", action="store_true", help="Use real LLM from .env (default: offline smoke mode).")

    # ui
    p_ui = sub.add_parser("ui", help="Launch the local NuwaWork Web Workbench on 127.0.0.1.")
    p_ui.add_argument("--host", default="127.0.0.1")
    p_ui.add_argument("--port", type=int, default=8765)
    p_ui.add_argument("--no-browser", action="store_true", help="Do not auto-open browser window.")

    args = parser.parse_args(argv)

    if args.command == "run":
        rt = _build_runtime(args.work_dir, use_llm=args.use_llm, enable_cache=not args.no_cache)
        res = rt.create_and_run(
            task_id=args.task_id,
            source_dir=args.source,
            output_root=args.output,
            user_text=args.text,
        )
        _print_json(res.to_dict())
        return 0 if res.state.value in ("SUCCEEDED", "PARTIAL", "WAITING_INPUT") else 1

    if args.command == "revise":
        rt = _build_runtime(args.work_dir, use_llm=args.use_llm, enable_cache=not args.no_cache)
        res = rt.revise_and_run(
            task_id=args.task_id,
            new_instruction=args.text,
            force_refresh_snapshot=args.refresh_snapshot,
        )
        _print_json(res.to_dict())
        return 0 if res.state.value in ("SUCCEEDED", "PARTIAL", "WAITING_INPUT") else 1

    if args.command == "answer":
        rt = _build_runtime(args.work_dir, use_llm=args.use_llm)
        res = rt.answer_question_and_resume(
            task_id=args.task_id,
            question_id=args.question_id,
            selected_option=args.choice,
        )
        _print_json(res.to_dict())
        return 0 if res.state.value in ("SUCCEEDED", "PARTIAL") else 1

    if args.command == "status":
        rt = _build_runtime(args.work_dir, use_llm=False)
        task = rt.repo.get_task(args.task_id)
        uncertain = rt.repo.list_uncertain_effects(args.task_id)
        _print_json({"task": task, "uncertain_effects": uncertain})
        return 0

    if args.command == "recover":
        rt = _build_runtime(args.work_dir, use_llm=False)
        receipts = rt.recover_task(args.task_id)
        _print_json(
            {
                "task_id": args.task_id,
                "reconciled": [
                    {
                        "effect_key": r.effect_key,
                        "state": r.state.value,
                        "target_dir": str(r.target_dir),
                        "reconciled": r.reconciled,
                        "attempt_count": r.attempt_count,
                    }
                    for r in receipts
                ],
            }
        )
        return 0

    if args.command == "cancel":
        rt = _build_runtime(args.work_dir, use_llm=False)
        new_epoch = rt.cancel_task(args.task_id)
        _print_json({"task_id": args.task_id, "state": "CANCELLED", "execution_epoch": new_epoch})
        return 0

    if args.command == "eval":
        from cua_agent.eval.runner import run_full_mvp_benchmark

        model = OpenAICompatibleAdapter(ModelConfig.from_env()) if args.use_llm else None
        report = run_full_mvp_benchmark(
            work_root=args.work_dir / "eval_runs",
            model=model,
            verbose=True,
        )
        args.output_report.parent.mkdir(parents=True, exist_ok=True)
        args.output_report.write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        _print_json(report["summary"])
        print(f"\nFull report written to {args.output_report.resolve()}")
        return 0

    if args.command == "ui":
        import webbrowser
        from cua_agent.web.server import create_server

        pkg_root = Path(__file__).resolve().parents[2]
        project_root = pkg_root if (pkg_root / "skills").exists() else Path.cwd()
        server, _ = create_server(
            work_dir=args.work_dir,
            project_root=project_root,
            host=args.host,
            port=args.port,
        )
        actual_port = server.server_address[1]
        url = f"http://{args.host}:{actual_port}"
        print(f"Cloud PC Office Agent Workbench listening on {url}", flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
        finally:
            server.server_close()
        return 0

    return 2


if __name__ == "__main__":
    raise SystemExit(main())
