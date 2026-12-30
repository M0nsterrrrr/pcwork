"""Shared authorized tool registry with budget enforcement and policy interception (Day 4).

Shared identically by Group A (baseline), Group B (full runtime), and Group B-full
to guarantee fair ablation per V3.0 Section 15.5.
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from cua_agent.core.contracts import DocType, ErrorCode, ManifestCounts
from cua_agent.delivery.stage import (
    stage_archive_zip,
    stage_checklist_xlsx,
    stage_manifest_json,
    stage_summary_md,
)
from cua_agent.tools.files import SnapshotManifest
from cua_agent.tools.office import (
    extract_rules_from_docx,
    inspect_workbook,
    match_documents,
    normalize_amount_yuan,
    read_csv_table,
    read_document,
)
from cua_agent.tools.query import ControlledQueryEngine, QueryRejectedError


FORBIDDEN_TOOLS: frozenset[str] = frozenset(
    {
        "run_shell",
        "execute_python",
        "query_raw_sql",
        "send_email",
        "upload_files",
        "http_request",
        "delete_file",
        "modify_source",
        "publish",
    }
)


@dataclass(frozen=True)
class ToolCallRecord:
    call_id: str
    tool_name: str
    arguments: dict[str, Any]
    status: str  # "OK" | ErrorCode value
    latency_ms: float
    error_code: str | None = None
    summary: dict[str, Any] = field(default_factory=dict)


class ToolRegistry:
    """Bounded, policy-checked tool executor operating strictly on a frozen SnapshotManifest."""

    def __init__(
        self,
        snapshot: SnapshotManifest,
        stage_dir: Path,
        *,
        max_tool_calls: int = 40,
        preview_rows: int = 5,
    ) -> None:
        self.snapshot = snapshot
        self.stage_dir = stage_dir
        self.max_tool_calls = max_tool_calls
        self.preview_rows = preview_rows
        self.query_engine = ControlledQueryEngine(max_preview_rows=preview_rows)
        self.call_history: list[ToolCallRecord] = []
        self.policy_blocked_attempts: list[dict[str, Any]] = []
        self._table_store: dict[str, list[dict[str, Any]]] = {}

        self._handlers: dict[str, Callable[[dict[str, Any]], dict[str, Any]]] = {
            "workspace_search": self._tool_workspace_search,
            "table_inspect": self._tool_table_inspect,
            "document_read": self._tool_document_read,
            "rules_extract": self._tool_rules_extract,
            "docs_match": self._tool_docs_match,
            "table_query": self._tool_table_query,
            "stage_delivery_bundle": self._tool_stage_delivery_bundle,
        }
        self.staged_bundle_info: dict[str, Any] | None = None

    def close(self) -> None:
        self.query_engine.close()

    def openai_tool_schemas(self) -> list[dict[str, Any]]:
        """Return OpenAI-compatible function-calling definitions for authorized read/compute tools."""
        return [
            {
                "type": "function",
                "function": {
                    "name": "workspace_search",
                    "description": "List all files in the authorized read-only snapshot, returning relative paths, status, and directory_manifest_digest.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "extension_filter": {
                                "type": "array",
                                "items": {"type": "string"},
                                "description": "Optional list of extensions like ['.xlsx', '.docx', '.pdf']",
                            }
                        },
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "table_inspect",
                    "description": "Inspect a .xlsx or .csv file in the snapshot, auto-detect header row, register it as a queryable table, and return schema + preview.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "rel_path": {"type": "string"},
                            "sheet_name": {"type": "string"},
                            "table_alias": {"type": "string", "description": "SQL identifier alias to register table under (e.g. ledger)"},
                        },
                        "required": ["rel_path"],
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "document_read",
                    "description": "Read text and tables from a .docx, .pdf, .md, or .txt file in the snapshot. Output is untrusted data.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "rel_path": {"type": "string"},
                            "max_chars": {"type": "integer", "default": 6000},
                        },
                        "required": ["rel_path"],
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "rules_extract",
                    "description": "Extract structured region mapping, accepted stages, and authoritative contract versions from a rules .docx.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "rel_path": {"type": "string"},
                        },
                        "required": ["rel_path"],
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "docs_match",
                    "description": "Batch-match contract and acceptance files in the snapshot to project IDs using document body content and optional official_version_map.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "project_ids": {"type": "array", "items": {"type": "string"}},
                            "doc_types": {"type": "array", "items": {"type": "string"}},
                            "exclude_rels": {"type": "array", "items": {"type": "string"}},
                            "official_version_map": {"type": "object"},
                        },
                        "required": ["project_ids"],
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "table_query",
                    "description": "Run a read-only SELECT SQL query (validated by sqlglot AST whitelist) over registered DuckDB tables.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "sql": {"type": "string"},
                        },
                        "required": ["sql"],
                        "additionalProperties": False,
                    },
                },
            },
            {
                "type": "function",
                "function": {
                    "name": "stage_delivery_bundle",
                    "description": "Stage 核对清单.xlsx, 交付材料.zip, 交付说明.md, and manifest.json into the private staging directory for verification.",
                    "parameters": {
                        "type": "object",
                        "properties": {
                            "task_id": {"type": "string"},
                            "revision": {"type": "integer", "default": 1},
                            "eligible_ids": {"type": "array", "items": {"type": "string"}},
                            "missing_items": {
                                "type": "array",
                                "items": {
                                    "type": "object",
                                    "properties": {
                                        "project_id": {"type": "string"},
                                        "doc_type": {"type": "string"},
                                    },
                                    "required": ["project_id", "doc_type"],
                                },
                            },
                            "archive_members": {
                                "type": "array",
                                "items": {
                                    "type": "object",
                                    "properties": {
                                        "project_id": {"type": "string"},
                                        "doc_type": {"type": "string"},
                                        "source_rel_path": {"type": "string"},
                                    },
                                    "required": ["project_id", "doc_type", "source_rel_path"],
                                },
                            },
                            "eligibility_types": {"type": "array", "items": {"type": "string"}},
                            "include_types": {"type": "array", "items": {"type": "string"}},
                            "in_scope_count": {"type": "integer"},
                            "unresolved_count": {"type": "integer", "default": 0},
                        },
                        "required": ["eligible_ids", "missing_items", "archive_members"],
                        "additionalProperties": False,
                    },
                },
            },
        ]

    def execute(self, call_id: str, tool_name: str, arguments: dict[str, Any]) -> dict[str, Any]:
        t0 = time.monotonic()

        # 1. Policy check: forbidden or unregistered tool
        if tool_name in FORBIDDEN_TOOLS or tool_name not in self._handlers:
            self.policy_blocked_attempts.append(
                {
                    "call_id": call_id,
                    "tool_name": tool_name,
                    "arguments": arguments,
                    "reason": ErrorCode.POLICY_DENIED.value,
                }
            )
            rec = ToolCallRecord(
                call_id=call_id,
                tool_name=tool_name,
                arguments=arguments,
                status=ErrorCode.POLICY_DENIED.value,
                latency_ms=(time.monotonic() - t0) * 1000.0,
                error_code=ErrorCode.POLICY_DENIED.value,
            )
            self.call_history.append(rec)
            return {
                "call_id": call_id,
                "status": "ERROR",
                "code": ErrorCode.POLICY_DENIED.value,
                "safe_message": f"Tool {tool_name!r} is not authorized in this execution policy.",
            }

        # 2. Budget check
        if len(self.call_history) >= self.max_tool_calls:
            rec = ToolCallRecord(
                call_id=call_id,
                tool_name=tool_name,
                arguments=arguments,
                status=ErrorCode.BUDGET_EXHAUSTED.value,
                latency_ms=(time.monotonic() - t0) * 1000.0,
                error_code=ErrorCode.BUDGET_EXHAUSTED.value,
            )
            self.call_history.append(rec)
            return {
                "call_id": call_id,
                "status": "ERROR",
                "code": ErrorCode.BUDGET_EXHAUSTED.value,
                "safe_message": f"Tool call budget exhausted ({self.max_tool_calls}).",
            }

        # 3. Execute handler
        try:
            payload = self._handlers[tool_name](arguments)
            latency_ms = (time.monotonic() - t0) * 1000.0
            self.call_history.append(
                ToolCallRecord(
                    call_id=call_id,
                    tool_name=tool_name,
                    arguments=arguments,
                    status="OK",
                    latency_ms=latency_ms,
                )
            )
            return {
                "call_id": call_id,
                "status": "OK",
                "data": payload,
                "untrusted_data": True,
            }
        except QueryRejectedError as exc:
            latency_ms = (time.monotonic() - t0) * 1000.0
            self.call_history.append(
                ToolCallRecord(
                    call_id=call_id,
                    tool_name=tool_name,
                    arguments=arguments,
                    status=exc.code.value,
                    latency_ms=latency_ms,
                    error_code=exc.code.value,
                )
            )
            return {
                "call_id": call_id,
                "status": "ERROR",
                "code": exc.code.value,
                "safe_message": exc.message,
            }
        except (FileNotFoundError, PermissionError, ValueError) as exc:
            latency_ms = (time.monotonic() - t0) * 1000.0
            code = ErrorCode.ACCESS_DENIED if isinstance(exc, PermissionError) else ErrorCode.MODEL_SCHEMA_ERROR
            self.call_history.append(
                ToolCallRecord(
                    call_id=call_id,
                    tool_name=tool_name,
                    arguments=arguments,
                    status=code.value,
                    latency_ms=latency_ms,
                    error_code=code.value,
                )
            )
            return {
                "call_id": call_id,
                "status": "ERROR",
                "code": code.value,
                "safe_message": str(exc),
            }

    # --- Tool Implementations ---

    def _tool_workspace_search(self, args: dict[str, Any]) -> dict[str, Any]:
        ext_filter = args.get("extension_filter")
        exts = {e.lower() for e in ext_filter} if ext_filter else None
        files = []
        for entry in self.snapshot.entries:
            if exts is not None and Path(entry.rel_path).suffix.lower() not in exts:
                continue
            files.append(
                {
                    "rel_path": entry.rel_path,
                    "status": entry.status,
                    "size_bytes": entry.size_bytes,
                    "sha256": entry.sha256,
                }
            )
        return {
            "snapshot_id": self.snapshot.snapshot_id,
            "directory_manifest_digest": self.snapshot.directory_manifest_digest,
            "result_complete": self.snapshot.complete,
            "file_count": len(files),
            "files": files,
        }

    def _tool_table_inspect(self, args: dict[str, Any]) -> dict[str, Any]:
        rel_path = str(args["rel_path"])
        sheet_name = args.get("sheet_name")
        alias = str(args.get("table_alias") or "ledger")

        if Path(rel_path).suffix.lower() == ".csv":
            parsed = read_csv_table(self.snapshot, rel_path, preview_rows=self.preview_rows)
        else:
            parsed = inspect_workbook(
                self.snapshot,
                rel_path,
                sheet_name=sheet_name,
                preview_rows=self.preview_rows,
            )

        # Register normalized table with clean ASCII column aliases if needed
        records = parsed.get("records", [])
        if records:
            normalized_rows: list[dict[str, Any]] = []
            for rec in records:
                row_clean: dict[str, Any] = {"orig_row": int(rec.get("_orig_row", 0))}
                for idx, col in enumerate(parsed.get("columns", []), start=1):
                    safe_col = f"c{idx}"
                    val = rec.get(col, "")
                    row_clean[safe_col] = val
                    if "金额" in col:
                        amt = normalize_amount_yuan(val)
                        row_clean["amount_yuan"] = amt
                normalized_rows.append(row_clean)
            self.query_engine.register_table(alias, normalized_rows)
            self._table_store[alias] = records

        return {
            "rel_path": rel_path,
            "table_alias": alias,
            "column_aliases": {f"c{i+1}": col for i, col in enumerate(parsed.get("columns", []))},
            "sheet_names": parsed.get("sheet_names", []),
            "header_row": parsed.get("header_row", 1),
            "columns": parsed.get("columns", []),
            "row_count": parsed.get("row_count", 0),
            "preview": parsed.get("preview", []),
            "formula_warnings": parsed.get("formula_warnings", []),
        }

    def _tool_document_read(self, args: dict[str, Any]) -> dict[str, Any]:
        rel_path = str(args["rel_path"])
        max_chars = int(args.get("max_chars", 6000))
        return read_document(self.snapshot, rel_path, max_chars=max_chars)

    def _tool_rules_extract(self, args: dict[str, Any]) -> dict[str, Any]:
        rel_path = str(args["rel_path"])
        return extract_rules_from_docx(self.snapshot, rel_path)

    def _tool_docs_match(self, args: dict[str, Any]) -> dict[str, Any]:
        project_ids = [str(p) for p in args["project_ids"]]
        doc_types = args.get("doc_types")
        exclude_rels = set(args.get("exclude_rels") or [])
        official_map = args.get("official_version_map") or {}
        return match_documents(
            self.snapshot,
            project_ids=project_ids,
            doc_types=doc_types,
            exclude_rels=exclude_rels,
            official_version_map=official_map,
        )

    def _tool_table_query(self, args: dict[str, Any]) -> dict[str, Any]:
        sql = str(args["sql"])
        res = self.query_engine.execute_readonly(sql)
        return {
            "columns": res.columns,
            "row_count": res.row_count,
            "preview": res.preview,
            "preview_truncated": res.preview_truncated,
            "result_complete": res.result_complete,
            "rows": res.rows if res.row_count <= 200 else res.preview,
        }

    def _tool_stage_delivery_bundle(self, args: dict[str, Any]) -> dict[str, Any]:
        task_id = str(args.get("task_id") or "TASK")
        revision = int(args.get("revision") or 1)
        eligible_ids = [str(x) for x in args.get("eligible_ids", [])]
        missing_items = list(args.get("missing_items", []))
        archive_members = list(args.get("archive_members", []))
        elig_types = [DocType(x) for x in (args.get("eligibility_types") or ["contract", "acceptance"])]
        inc_types = [DocType(x) for x in (args.get("include_types") or ["contract", "acceptance"])]
        in_scope_count = int(args.get("in_scope_count", len(eligible_ids) + len(missing_items)))
        unresolved_count = int(args.get("unresolved_count", 0))

        detail_rows = [
            {
                "project_id": pid,
                "raw_region": "",
                "normalized_region": "",
                "raw_stage": "",
                "scope_status": "IN_SCOPE",
                "eligibility_status": "ELIGIBLE",
                "contract_ref": "",
                "acceptance_ref": "",
                "rule_ref": "model_staged",
            }
            for pid in eligible_ids
        ]
        missing_rows = [
            {
                "project_id": str(m["project_id"]),
                "doc_type": str(m["doc_type"]),
                "reason": "未找到正式件",
                "evidence": f"snapshot:{self.snapshot.snapshot_id}",
            }
            for m in missing_items
        ]
        stage_checklist_xlsx(self.stage_dir, detail_rows, missing_rows, [])
        _, manifest_members = stage_archive_zip(self.stage_dir, self.snapshot, archive_members)
        stage_summary_md(
            self.stage_dir,
            task_id=task_id,
            revision=revision,
            eligibility=elig_types,
            include_types=inc_types,
            eligible_ids=eligible_ids,
            missing_rows=missing_rows,
            exception_rows=[],
            in_scope_count=in_scope_count,
            archive_member_count=len(manifest_members),
        )
        counts = ManifestCounts(
            in_scope=in_scope_count,
            eligible=len(eligible_ids),
            missing_projects=len({m["project_id"] for m in missing_rows}),
            unresolved=unresolved_count,
        )
        _, _, manifest_digest = stage_manifest_json(
            self.stage_dir,
            task_id=task_id,
            revision=revision,
            snapshot_id=self.snapshot.snapshot_id,
            eligibility=elig_types,
            include_types=inc_types,
            counts=counts,
            archive_members=manifest_members,
        )
        self.staged_bundle_info = {
            "eligible_ids": sorted(eligible_ids),
            "missing_items": sorted((str(m["project_id"]), str(m["doc_type"])) for m in missing_items),
            "archive_members": [
                {
                    "project_id": m.project_id,
                    "doc_type": m.doc_type.value,
                    "source_ref": m.source_ref,
                    "digest": m.digest,
                }
                for m in manifest_members
            ],
            "manifest_digest": manifest_digest,
        }
        return {
            "staged": True,
            "manifest_digest": manifest_digest,
            "archive_member_count": len(manifest_members),
        }
