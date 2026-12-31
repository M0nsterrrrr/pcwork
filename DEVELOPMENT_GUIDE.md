# NuwaWork（云 PC 办公智能体与任务执行框架）完整开发过程与新员工上手指南

> **适用读者**：新加入项目的研发、算法与测试工程师  
> **代码仓库**：`https://github.com/M0nsterrrrr/pcwork`（主分支 `main`）  
> **运行环境**：Windows 10/11（PowerShell 5.1+）· Python 3.13（兼容 3.11+）· 本地回环服务 `http://127.0.0.1:8765`

---

## 1. 项目定位与核心设计哲学

**NuwaWork** 是一个面向本地 / 云 PC 场景的**非 GUI、受控本地办公智能体与任务执行框架（Computer-Use Office Agent Harness）**。

与依赖截图与鼠标点击的通用 GUI Agent，或直接把无防护 `bash`/`eval` 交给 LLM 的裸循环不同，NuwaWork 贯彻三条不可妥协的工程原则：

1. **模型提议，运行时裁决（Model Proposes, Runtime Decides）**：LLM 负责理解意图、动态规划、调用结构化原子工具与撰写结论；**数据计算、文件边界、高危确认、写前备份、证据复读核验、原子发布对账**全部由确定性 Python/SQLite/DuckDB 运行时裁决，绝不轻信模型自报成功。
2. **双引擎协同（通用自主泛化 + 确定性 DAG 增量复用）**：
   - **自主思考规划引擎（`AutonomousWorkspaceAgent`）**：面向开放式本地办公、文档排版、数据分析、联网调研、系统排查与跨工具协作，提供 28 项原子工具 + 动态 MCP + 渐进式 `SKILL.md`。
   - **结构化 DAG 血缘引擎（`AgentRuntime`）**：面向台账核对、齐套归档等高确定性多轮改口业务，通过 SQLite 7 表 + 依赖哈希 + `execution_epoch` 围栏 + Windows 同卷禁覆盖发布，实现改口时毫秒级增量复用（25 场景实测多轮词元节省率 > 90%）。
3. **本机全能力与最小爆炸半径并存**：在「请求审查（默认）」模式下，读操作自由探索、写/删/命令执行必须展示**白话目的 + 代码行为扫描 + Diff 预览**并经人工批准且写前自动备份可回滚；同时提供「⚡ 极速模式（自动放行仍留备份审计）」与「🛡 严格只读隔离模式」。

---

## 2. 完整开发演进路线（从 V3.0 RFC 到当前版本）

理解 NuwaWork 的演进历史，能帮助新同学快速明白“为什么代码长现在这样”，避免重复踩坑：

| 阶段 | Git 里程碑 | 核心目标与关键架构决策 | 解决的痛点 |
| :--- | :--- | :--- | :--- |
| **Phase 0：V3.0 架构裁剪** | 设计评审 | 从 3–5 人生产级 RFC 务实裁剪为单机高价值 MVP：保留 **7 张 SQLite 核心表 + `execution_epoch` + `effects` 崩溃对账 + 缺失依赖摘要**；用 **加固 DuckDB + `sqlglot` AST 只读白名单** 替代手写 JSON 查询 DSL；砍掉分布式租约心跳。 | 避免过度工程化拖垮进度，同时保障泛化任务（如 `FULL OUTER JOIN` 对比采购清单）的表达力。 |
| **Phase 1：V3.0 核心 MVP & 25 场景实测** | `bf3e8d8` / `6bc7e87` | 落地真实格式脏数据（`.xlsx`/`.docx`/`.pdf`）、独立防作弊评分器 `oracle.py`、Windows 稳定快照（区分 `INPUT_BUSY`/`ACCESS_DENIED`/`INPUT_CHANGED`）、4 件套交付核验、25 场景 A/B/B-full 实测与 3 项故障演练。 | 拿到端到端客观真值与消融指标（最终误报率 0.0%）。 |
| **Phase 2：NuwaWork 工作台 + 上下文工程 + 联网检索** | `6bc7e87` | 构建本机回环单页工作台（模拟桌面工作区体验）、12 家 OpenAI 兼容模型提供商配置、自主规划循环（流式思维链 + 实时 Markdown 渲染）、**3 层上下文压缩与工作记忆**、百炼 CLI/MCP + 免 Key Bing 实时检索与 SSRF 防护 `web_fetch`。 | 解决单场景写死脚本无法泛化、长任务上下文溢出暂停、缺少实时搜索的问题。 |
| **Phase 3 (P0)：吸收 NOCA / Deep Agents / DeerFlow 精华** | `6c4b45a` | 落地 **渐进式 `SKILL.md` 引擎**（Layer 1 索引仅 ~30 tokens/个，命中后 `skill_load` 按需加载）、**跨任务长期记忆 `UserMemoryStore`**（拒存密钥）、**NOCA 精确参数 SHA-256 指纹审批 + 写前自动备份一键回滚**、**自主模式代码级证据门禁**（拦截“幽灵宣称”）。 | 防止系统提示词膨胀、消除跨任务重复查路径、确保本机改动可审计可回滚、杜绝模型虚报文件已生成。 |
| **Phase 4 (P1)：吸收 OfficeCLI / DeerFlow 子代理** | `1bc05b2` | 新增元素级无损 Office 工具套件（`docx_inspect_elements` / `docx_patch_elements` / `xlsx_write_sheet` / `pptx_read` / `pptx_create`）、**只读并发子代理 `subagent_inspect`**（多文档/网页并发阅读并压缩返回摘要）、右侧抽屉内联富文本预览。 | 解决 Word 局部改字破坏原排版、批量读多文件撑爆主上下文的问题。 |
| **Phase 5 (P2)：吸收 OpenWork 生态连接能力** | `d1b7f4f` | 新增 **GitHub `SKILL.md` 一键导入/仓库目录扫描**、**零依赖 `stdio`/`HTTP` MCP 工具总线**（兼容 `mcpServers` JSON）、**NOCA 审批的本机 PowerShell / Python 执行（带超时进程树回收）**、修复自主模式 `ask_user` 裁决后 `/answer` 流式续跑。 | 打通社区技能与外部 MCP 生态，补齐本机脚本/排障执行能力。 |
| **Phase 6 (UX)：全流程对话体验打磨** | `117089f` / `1e5ac40` | 实现**思考过程默认折叠、输出正文自动收起并置顶计时**；实装输入框 `+` 级联技能/文件/MCP 菜单与 `pinned_skills` 预加载；重构审批卡片为**白话目的 + 行为标签 + 折叠源码**；新增「🔒 请求审查 / ⚡ 极速 / 🛡 严格只读」弹窗与中途切极速；将审批卡片归入折叠时间线并自动压缩为单行，确保最终回答始终清晰可见。 | 解决高危卡片刷屏遮挡最终回复、用户看不懂原始命令 Diff 只能盲点批准的体验痛点。 |
| **Phase 7 (Audit)：全库安全与逻辑审计加固** | `d3de9e6` | 由 3 个专项维度完成全代码库审计并修复 20+ 项 P0/P1 缺陷（详见第 6 节），新增 10 项审计回归测试。 | 消除路径删除、SSRF、子进程密钥泄漏、取消死锁、XSS、重启断流等上线隐患。 |
| **Phase 8 (Convergence & Eval)：底座收敛 + 真实模型 3 份硬核评测** | 当前版本 | 落地 `UnifiedTaskRuntime`（共享 SQLite 7 表 `artifacts`/`step_runs`、`IndependentVerifier` 与 `SafePublisher` 的双路径路由架构）；补齐真实 LLM 约束解析/补丁/SQL 自修复算法层与 TF-IDF 显著性上下文摘要；完成真实 `qwen4-max` 25 场景（含 C15–C18 全额补丁 Token 核算）、5 场景上下文消融（标定长/短任务适用边界）及失败归因挽回 3 份评测报表（详见 [EVAL_REPORT.md](EVAL_REPORT.md)），全量 **67/67** 单测通过。 | 彻底消除“底层状态/核验割裂”与“统计口径漏洞”，产出经得起算法与系统深挖的简历量化数据。 |

---

## 3. 系统架构全景与执行数据流

### 3.1 分层架构图

```mermaid
flowchart TD
    UI["Web 工作台 (index.html · SSE + Markdown + 审批/抽屉)"] -->|127.0.0.1 + Session Token + Host校验| SRV["Loopback HTTP Server (web/server.py)"]
    CLI["纯 Python CLI (cli.py)"] --> RT["V3.0 DAG 运行时 (core/runtime.py)"]

    SRV --> BUS["TaskEventBus (内存缓冲 + traces/*.jsonl 持久化)"]
    SRV --> AUTO["自主规划引擎 (core/autonomous.py)"]
    SRV --> RT

    subgraph BRAIN["认知、上下文与生态扩展层"]
        PROV["12家模型提供商配置 (adapters/providers.py)"] --> LLM["OpenAI 兼容流式适配器 (adapters/model.py)"]
        CTX["3层上下文工程 (core/context.py)"]
        SKL["渐进式 SKILL.md 引擎 (core/skills.py)"]
        MEM["长期记忆 UserMemoryStore (core/memory.py)"]
        MCP["MCP 工具总线 stdio/HTTP (tools/mcp_client.py)"]
    end

    AUTO --> LLM
    AUTO --> CTX
    AUTO --> SKL
    AUTO --> MEM
    AUTO --> MCP

    subgraph TOOLS["受控原子工具层 (28+ 项)"]
        FS["文件边界与稳定快照 (tools/files.py)"]
        OFF["Office 解析/样式/元素级编辑 (office.py / docx_style.py / office_edit.py)"]
        DBQ["加固 DuckDB + sqlglot 只读查询 (tools/query.py)"]
        WEB["联网搜索 + SSRF防护抓取 (tools/web_search.py)"]
        EXEC["NOCA 审批本机写/Shell/Python + 写前备份"]
    end

    AUTO --> TOOLS
    RT --> TOOLS

    subgraph SAFETY["状态持久化与原子交付门禁"]
        SQL["SQLite WAL 7张核心表 (storage/repo.py)"]
        STG["暂存构建 stage.py + 核验 verify.py"]
        PUB["同卷 MoveFileExW 禁覆盖发布与崩溃对账 (publish.py)"]
    end

    AUTO --> SAFETY
    RT --> SAFETY
```

### 3.2 自主模式单轮执行与审批时序

```mermaid
sequenceDiagram
    participant U as 用户浏览器 (index.html)
    participant S as HTTP/SSE 服务 (server.py)
    participant A as AutonomousWorkspaceAgent
    participant M as LLM (OpenAI 兼容流)
    participant D as 交付核验与发布 (verify/publish)

    U->>S: POST /api/tasks (stream=true, access_mode, pinned_skills)
    S-->>U: 202 Accepted (task_id, stream_url)
    U->>S: EventSource GET /api/tasks/{id}/stream?after=0

    loop 最多 32 轮（含 3 层上下文压缩 & 断路器）
        A->>M: chat_stream(system_policy + task_facts + compacted_history)
        M-->>A: THINKING_DELTA / ASSISTANT_DELTA / tool_calls
        A-->>S: 发布 SSE 事件（UI 实时渲染并折叠思考）
        alt 只读 / 暂存区工具
            A->>A: 直接执行并记录 WorkingMemory
        else 高危本机操作 (local_write / shell / python / mcp)
            alt access_mode == full_auto 或任务已切极速
                A-->>S: AUTO_APPROVED_ACTION（仍自动备份原件）
            else 请求审查模式
                A->>S: request_user_confirmation（阻塞等待 Event）
                S-->>U: CONFIRM_ACTION_REQUIRED（白话目的 + 风险标签 + 折叠源码）
                U->>S: POST /confirm-action (approved / enable_turbo) 或 /cancel
                S-->>A: 唤醒门禁继续或中止
            end
        end
    end

    A->>D: 代码级证据门禁检查 + verify_staged_directory + MoveFileExW 原子发布
    D-->>A: PublishReceipt
    A-->>S: VERIFIED_PUBLISHED（UI 自动收起过程块，展示最终 Markdown 回复与交付卡）
```

---

## 4. 代码仓库目录与模块职责清单

### 4.1 核心源码 (`src/cua_agent/`)

| 模块路径 | 核心职责与关键类/函数 |
| :--- | :--- |
| `src/cua_agent/cli.py` | 统一命令行入口：`run` / `revise` / `answer` / `status` / `recover` / `cancel` / `eval` / `ui`（先绑定端口再拉起浏览器）。 |
| **Adapters（模型适配层）** | |
| `src/cua_agent/adapters/model.py` | `ModelConfig`、`OpenAICompatibleAdapter`（同步 `chat` + 流式 `chat_stream`，兼容 `reasoning_content`、工具调用增量拼接、`.env` 加载）。 |
| `src/cua_agent/adapters/providers.py` | `ModelProfileStore`：内置 12 家模型提供商预设（阿里 Token Plan、OpenAI、Gemini、Claude、Kimi、MiniMax、DeepSeek、智谱 Z.ai、Qwen、火山、OpenRouter、自定义），支持掩码回显与原子写回 `.env`（不破坏其他密钥）。 |
| **Core（核心引擎与认知层）** | |
| `src/cua_agent/core/unified_runtime.py` | `UnifiedTaskRuntime` 与 `route_execution_mode`：统一双引擎调度门面与路由分流器，共享同一套 SQLite `TaskRepository`、`IndependentVerifier`、`SafePublisher` 与扩展注册表。 |
| `src/cua_agent/core/llm_algorithms.py` | 真实 LLM 算法决策层：`llm_parse_initial_constraints`（含否定约束消歧与自修复）、`llm_propose_constraint_patch`（白名单字段补丁与矛盾检测）、`run_controlled_generalization_agent`（G01–G05 真模型 DuckDB SQL + 错误反馈自修复）。 |
| `src/cua_agent/core/autonomous.py` | `AutonomousWorkspaceAgent`：通用自主规划主循环（28 项工具 Schema + 动态 MCP 注入、NOCA 精确参数审批与白话命令解析 `_analyze_command_human_summary`、写前备份与 `restore_backup`、并发只读子代理、统一接入 `IndependentVerifier.verify_generic_staged` 与 SQLite `artifacts`/`step_runs` 注册、断路器与阶段性收尾）。 |
| `src/cua_agent/core/context.py` | 3 层上下文工程：`AgentWorkingMemory`（Tier 0 固定工作记忆）、`compact_tool_history`（Tier 1 失败清除 + **TF-IDF 频次降权显著性摘要 `_extract_salient_lines` + `obs_read` 防抖动钉选**）、`ContextBudgetManager`（Tier 2 72% 软压缩 + Tier 3 90% 重建且严格保留初始用户任务和 assistant-tool 配对）。 |
| `src/cua_agent/core/skills.py` | `SkillRegistry`：渐进式 `SKILL.md` 解析（Layer 1 索引 / Layer 2 按需加载）、用户技能增删改、GitHub 单个文件/目录/仓库扫描导入（域名白名单 + 代理支持）。 |
| `src/cua_agent/core/memory.py` | `UserMemoryStore`：跨任务长期记忆持久化（`.cua_workbench/memory/user_memory.json`），内置正则拦截 API Key/Token/密码，防止敏感信息写入记忆。 |
| `src/cua_agent/core/runtime.py` | `AgentRuntime`：V3.0 结构化 DAG 任务编排器，驱动 `r1` / `r2` / `r3` 多轮改口、歧义暂停恢复、血缘命中复用与发布对账。 |
| `src/cua_agent/core/planner.py` | 动态 DAG 计划生成器、约束补丁（`ConstraintPatch`）与计划补丁（`PlanPatch`）应用与校验。 |
| `src/cua_agent/core/lineage.py` | 数据血缘计算（步骤输入指纹、目录清单摘要联动，实现“缺失也有依赖”的精确失效）。 |
| `src/cua_agent/core/contracts.py` | 全系统 Pydantic/Dataclass 强类型契约（状态枚举、错误码、交付文件名常量、Manifest 模型）。 |
| **Tools（受控工具层）** | |
| `src/cua_agent/tools/files.py` | `AuthorizedRoot`（拦截路径穿越、绝对路径、NTFS ADS、符号链接/目录联接、Windows 保留设备名）与 `SnapshotManager`（Windows 稳定快照复制，区分 `INPUT_BUSY` / `ACCESS_DENIED` / `INPUT_CHANGED`）。 |
| `src/cua_agent/tools/office.py` | 脏 Excel 智能找表头/保前导零读取、`.docx`/`.pdf`/文本与 `.cfg`/`.vcfg` 等配置文件安全读取、规则文档抽取与批量匹配。 |
| `src/cua_agent/tools/office_edit.py` | OfficeCLI 风格元素级编辑：`docx_inspect_elements`、`docx_patch_elements`（快照原始段落引用避免插段索引漂移）、`xlsx_write_sheet`（表头与空白前缀公式防注入 + 危险函数拦截）、`pptx_read`（递归组合图形）、`pptx_create`。 |
| `src/cua_agent/tools/docx_style.py` | Word 模板样式蓝图抽取（边距/配色/字号/表格样式）与整文档版式迁移。 |
| `src/cua_agent/tools/query.py` | `ControlledQueryEngine`：锁定 `enable_external_access=false` 与 `lock_configuration=true` 的内存 DuckDB + `sqlglot` 只读 `SELECT` AST 白名单校验。 |
| `src/cua_agent/tools/web_search.py` | `web_search`（百炼 CLI/MCP 优先，自动回退免 Key Bing）与 `web_fetch`（SSRF 严格校验 `is_global` + 3xx 重定向逐跳校验 + HTML 正文提取）。 |
| `src/cua_agent/tools/mcp_client.py` | `MCPRegistry`、`call_stdio_mcp`（环境变量白名单隔离防密钥泄漏 + stderr 防死锁线程 + Windows 进程树 `taskkill /F /T` 回收）、`call_http_mcp`（支持 JSON 与 SSE 响应）。 |
| `src/cua_agent/tools/registry.py` | V3.0 DAG 引擎工具注册与策略门禁（用于 A/B 评测与 Prompt 注入越权拦截）。 |
| **Delivery & Storage（存储与交付层）** | |
| `src/cua_agent/storage/repo.py` | `TaskRepository`：SQLite WAL 模式 7 张核心表（`tasks` / `revisions` / `plans` / `step_runs` / `artifacts` / `dependencies` / `effects`）与 `execution_epoch` 乐观围栏。 |
| `src/cua_agent/delivery/stage.py` | 暂存区交付物生成（核对清单 `.xlsx`、防 ZipSlip 归档 `.zip`、交付说明 `.md`、`manifest.json`）。 |
| `src/cua_agent/delivery/verify.py` | 发布前核验门禁：检查文件完整、表格无公式注入、正文无宿主机路径或 `sk-*` 密钥泄漏、跨版本一致性。 |
| `src/cua_agent/delivery/publish.py` | `AtomicPublisher`：Windows 同卷 `MoveFileExW` 禁覆盖原子发布、发布后复读校验与崩溃恢复对账（`reconcile`）。 |
| **Web & Eval（工作台与评测层）** | |
| `src/cua_agent/web/server.py` | 本地回环多线程 HTTP/SSE 服务、`TaskEventBus`、`WorkbenchState`（单任务并发锁、非阻塞 `/cancel` 唤醒审批门禁、DNS Rebinding `Host` 校验、`Session Token` 鉴权）。 |
| `src/cua_agent/web/static/index.html` | 零构建单页前端应用（深色工作台 UI、流式 Markdown 渲染、`+` 级联菜单、模式切换弹窗、可折叠思考与审批时间线、模型/技能/MCP/记忆管理弹窗）。 |
| `src/cua_agent/eval/*` | 6 项目真实格式脏数据生成器（`fixtures_main.py`）、独立评分器（`oracle.py`）、25 场景定义（`scenarios.py`）与 A/B/B-full 评测运行器（`runner.py`）。 |

### 4.2 内置专家技能 (`skills/`)

- `skills/resume-formatter/SKILL.md`：简历版式分析与无损模板迁移 SOP
- `skills/office-audit/SKILL.md`：台账核对、DuckDB SQL 稽核与合规审查 SOP
- `skills/web-researcher/SKILL.md`：多源联网调研、交叉核实与引用输出 SOP
- `skills/config-tuner/SKILL.md`：本地配置（如 `.cfg`/`.ini`/`.json`）安全读取、备份与调优 SOP

### 4.3 自动化测试套件 (`tests/`，共 67 项全绿)

| 测试文件 | 覆盖范围 |
| :--- | :--- |
| `tests/test_day1_fixtures_and_oracle.py` | 真实脏数据可读性 + 独立评分器 11 项防作弊拦截规则 |
| `tests/test_day2_files_and_storage.py` | 路径边界、Windows 文件锁分类、目录缺失依赖失效、SQLite 7 表与 epoch 围栏 |
| `tests/test_day3_parsers_and_query.py` | 脏 Excel/Word/PDF 解析 + 加固 DuckDB/`sqlglot` 注入拦截与 C06/G02/G04 泛化查询 |
| `tests/test_day4_to_day8_e2e.py` | r1/r2/r3 端到端血缘复用、缓存磁盘失效重算、25 场景基准与 3 项故障演练、CLI 命令 |
| `tests/test_context_and_web.py` | `.cfg` 读取、Tier 1 记忆压缩与 `obs_read` 回看、断路器与阶段性汇报、SSRF 防护 |
| `tests/test_p0_skills_memory_noca.py` | 渐进式 `SKILL.md`、`UserMemoryStore` 密钥拒绝、NOCA 审批/写前备份回滚、证据门禁 |
| `tests/test_p1_office_and_subagent.py` | 元素级 DOCX/XLSX/PPTX 读写、只读并发子代理压缩、内联产物预览 |
| `tests/test_p2_github_skills_and_mcp.py` | GitHub 技能导入、真实 stdio/HTTP MCP 联调、PowerShell/Python 审批与风险识别、`ask_user` 续跑、极速模式与白话命令解析 |
| `tests/test_web_workbench.py` | Web 服务安全边界、流式任务与敏感审批门禁 |
| `tests/test_audit_fixes.py` | 10 项代码审计专项回归（空名删技能、云元数据 SSRF、MCP 密钥隔离、`.env` 保全、ZipSlip、Tier-3 重建保任务、DOCX 插段索引、Excel 空白前缀公式、SSE 重启游标、非阻塞 `/cancel` + DNS Rebinding） |
| `tests/test_unified_and_algorithms.py` | 5 项架构收敛与算法单测（`UnifiedTaskRuntime` 路由与共享 SQLite `artifacts`/`S_VERIFY`、`verify_generic_staged` 防密钥/公式注入、LLM 约束解析/补丁自修复、DuckDB SQL 自修复、失败归因分析） |

---

## 5. 核心子系统关键机制（新员工必读）

### 5.1 为什么存在两套运行模式？何时走哪套？

- **自主思考规划模式（默认，UI 选「自主思考规划」）**：调用 `AutonomousWorkspaceAgent.run_task()`。适用于 95% 的日常云 PC 办公、写文档、改格式、联网搜索、系统排查、执行脚本和挂载 MCP 任务。模型自主规划并迭代工具调用，最后将暂存区交付物经证据门禁与 `AtomicPublisher` 原子发布到同卷隔离目录（如 `D:\CUA_交付结果\<工作区名>\<task_id>-r1`）。
- **V3.0 DAG 核对模式（UI 选「V3.0 DAG 核对」或 CLI `run`/`revise`）**：调用 `AgentRuntime`。适用于固定结构的台账齐套审查，支持多轮改口时通过 `dependencies` 表哈希命中直接跳过未受影响的解析步骤（`REUSED`）。

### 5.2 三层上下文工程如何避免长任务爆窗或遗忘目标？

在 `AutonomousWorkspaceAgent` 的每一轮模型调用前，都会按以下顺序治理上下文：

1. **Tier 0（`AgentWorkingMemory`）**：提炼每轮工具执行的高价值发现（文件路径、网页标题）和去重后的失败记录，永久钉在 `task_facts` 区块中，模型不会重复试错死路。
2. **Tier 1（`compact_tool_history`）**：保留最近 2 轮完整工具观测；更早的失败调用压缩为 1 行摘要，超过阈值的成功大文本外置落盘为 `obs_<idx>_<id>.json`，上下文中只保留摘要句柄，模型需要细节时可随时调用 `obs_read(obs_id)` 回看。
3. **Tier 2 / Tier 3（`ContextBudgetManager`）**：估算 Token 超过可用预算 72% 时触发软压缩，超过 90% 时触发结构化重建（`_safe_history_tail` 保证**永远保留首条 `user` 原始指令**，且向前回溯包含 `assistant.tool_calls` 防止产生孤儿 `role: tool` 导致 OpenAI API 报 HTTP 400）。
4. **单次观测截断保护**：任何工具返回超过 28,000 字符时，自动将完整内容外置到 `obs_scratch_dir` 并返回合法 JSON 摘要，防止单条大结果撑爆上下文或破坏 JSON 解析。

### 5.3 NOCA 审批、写前备份与极速模式

- **精确参数绑定**：每个高危动作在弹窗前会计算 `args_sha256` 参数指纹；`local_shell_exec` / `local_python_exec` 会经过 `_analyze_command_human_summary()` 静态扫描，自动识别行为标签（只读排查 / 写文件 / 删除 / 修改系统 / 网络下载）与白话说明，避免用户面对满屏原始代码盲点批准。
- **中途无缝切极速**：用户既可在对话开始前通过输入框底栏切换 `🔒 请求审查 / ⚡ 极速 / 🛡 严格只读`，也可在弹窗中点击「⚡ 允许并开启本任务极速」，底层通过 `state.enable_task_turbo(task_id)` + `turbo_check` 实时生效。
- **极速模式不等于放弃安全**：在极速模式下，覆盖已有本机文件前**仍强制生成 SHA-256 备份**（存于 `.cua_workbench/backups/`），且 `overwrite=False` 语义依然生效，绝不悄悄覆盖未授权覆盖的目标文件。

### 5.4 SSE 事件流与前端时间线顺序约定

- `TaskEventBus` 对 `THINKING_DELTA` / `ASSISTANT_DELTA` 仅在内存中流式推送以保证低延迟，其余结构化事件全部追加写入 `.cua_workbench/traces/<task_id>.jsonl`。
- 重启服务后，`TaskEventBus` 会在 `publish()` / `wait_next()` 时自动先加载磁盘历史，且 SSE `/stream` 游标严格按**列表下标（`cursor += len(batch)`）**推进，避免因未持久化 delta 造成的 `seq` 跳号丢事件。
- 前端单个助手轮次 DOM 结构固定为：`nuwa-turn` -> `[nuwa-proc-wrap（包含 STATUS / PLAN / 深度思考 / TOOL_CALL / CONFIRM_ACTION_REQUIRED 卡片）]` -> `[assistant-card（最终 Markdown 正文）]` -> `[nuwa-answer-footer]` -> `[deliver-card]`。当 `ASSISTANT_DELTA` 开始或 `VERIFIED_PUBLISHED` 到达时，自动折叠 `nuwa-proc-wrap`，保证最终回答永远醒目地展示在最下方。

---

## 6. 安全边界与全库代码审计加固清单

以下安全不变量在后续开发中**严禁破坏**（均已在 `tests/test_audit_fixes.py` 中设有回归用例）：

| 风险类别 | 审计发现的问题 | 已落地的防护机制 |
| :--- | :--- | :--- |
| **目录误删（P0）** | `delete_user_skill("")` 或 `"."` 会把整个用户技能根目录删掉 | `skills.py` 强制校验正则 `^[a-zA-Z0-9_-]{1,80}$` + 父目录归属检查，且仅允许删除子目录。 |
| **云元数据 SSRF（P0）** | `web_fetch` 仅判 `is_private`，未拦阿里云元数据 `100.100.100.200`（CGNAT）及 302 重定向跳转内网 | `web_search.py` 强制 `ip_obj.is_global` + IPv4-mapped 解包 + DNS 解析失败默认拒绝 + `_SafeRedirectHandler` 逐跳重检（最多 5 跳）。 |
| **子进程密钥泄漏（P0）** | `call_stdio_mcp` 继承全量 `os.environ`，把宿主机 `CUA_API_KEY` 泄漏给第三方 MCP | `mcp_client.py` 改为 OS 基础环境变量白名单（`_SAFE_STDIO_ENV_KEYS`）+ 服务器显式配置 `env`。 |
| **`.env` 密钥丢失（P0）** | 切换模型时重写 `.env` 覆盖了用户原有的 `DASHSCOPE_API_KEY` 与注释 | `providers.py` 改为原子原位增量更新仅 `CUA_*` 键，完整保留其他键与注释。 |
| **取消死锁（P0）** | 全局 `runtime_lock` 跨 300s 审批等待持有，导致 `/cancel` 卡死 | `server.py` 改为单任务运行锁（重入返回 `409`），`/cancel` 无锁立即递增 `execution_epoch` 并唤醒拒绝所有挂起审批门禁。 |
| **DNS Rebinding & 路径注入（P0）** | 未校验 `Host` 头与 `task_id` 格式；文件夹弹窗用字符串拼接 PowerShell | `server.py` 强制校验 `Host ∈ {127.0.0.1, localhost}`、校验 `task_id` 正则、弹窗参数改为进程 `env` 传入；`stage.py` 校验 `project_id` 防 ZipSlip。 |
| **前端 XSS 与引号逃逸（P0）** | `esc()` 未转义单引号，动态链接未校验协议，含单引号/反斜杠的路径破坏内联 `onclick` | `index.html` 增加 `'` 转义、`escJs()` JS 字符串转义与 `safeHref()`（仅放行 `http://`/`https://`）。 |
| **Office 公式与索引错位（P1）** | `insert_after_paragraph` 后后续补丁索引漂移；表头或 `\t=` 前缀绕过公式防注入 | `office_edit.py` 变更前先快照 `orig_paragraphs`；表头与数据均做空白剥离前缀中和，且拦截 `WEBSERVICE`/`HYPERLINK`/DDE 公式。 |
| **临时脚本污染交付（P1）** | `local_python_exec` 把临时脚本写在 `stage_dir/_exec`，随交付物发布出去 | `autonomous.py` 迁至私有 `snapshot_dir/_exec`，不污染交付目录。 |

---

## 7. 高频二次开发手册（Extension Recipes）

### 7.1 如何新增一个原子工具（Atomic Tool）

1. **实现确定性工具函数**：在 `src/cua_agent/tools/` 下对应模块编写纯函数，返回结构化 `dict`（包含 `"status": "OK"` 或 `"ERROR"`；若内容来自外部文件/网页，务必加上 `"untrusted_data": True`）。
2. **注册 OpenAI Function Schema**：在 `src/cua_agent/core/autonomous.py` 的 `_tool_schemas()` 中添加该工具的 JSON Schema（若属于高危写/执行工具，仅在 `access_mode != "workspace_strict"` 时暴露）。
3. **接入分发与权限门禁**：在 `AutonomousWorkspaceAgent._dispatch_tool()` 中添加分支；涉及本机写入或外部副作用的，必须走 `self._request_approval(...)` 门禁并在覆盖前调用 `_create_prewrite_backup(...)`。
4. **前端可读标签**：在 `src/cua_agent/web/static/index.html` 的 `formatToolHumanLabel()` 中为其补充中文步骤标签。
5. **补充单元测试**：在 `tests/` 下添加至少 1 个正向与 1 个异常/边界测试用例。

### 7.2 如何新增内置或社区专家技能（`SKILL.md`）

- **内置技能**：在 `skills/<skill-name>/SKILL.md` 新建文件，使用 YAML Frontmatter 声明 `name`、`description`、`triggers`：
  ```markdown
  ---
  name: my-new-skill
  description: 一句话说明适用场景（会直接出现在 Layer 1 索引里，尽量控制在 30 字内）
  triggers:
    - 关键词1
    - 关键词2
  ---

  # 详细执行步骤（Layer 2，仅命中后加载）
  1. 先调用 ...
  2. 输出必须满足 ...
  ```
- **社区技能**：在 Web UI 点击左侧「🧩 专家技能库」→ 粘贴任意 GitHub `SKILL.md` 文件链接、目录 `tree/` 链接或仓库根链接，即可一键导入或批量扫描导入至 `.cua_workbench/skills/`。

### 7.3 如何新增一家模型提供商

编辑 `src/cua_agent/adapters/providers.py` 中的 `PROVIDER_PRESETS` 列表，追加一条包含 `id`、`name`、`base_url`、`default_model`、`suggested_models`、`default_context_tokens`、`default_output_tokens` 的预设即可，前端配置弹窗会自动渲染，无需改 HTML。

### 7.4 如何挂载与调试外部 MCP 服务器

- **通过 UI**：点击左侧「🔌 MCP 工具总线」→ 直接粘贴标准 `{"mcpServers": {...}}` JSON → 点击「🔍 探测工具」。
- **安全须知**：
  - `stdio` 进程默认剥离宿主机 `CUA_API_KEY` 等敏感变量；如果该 MCP 服务器需要独立 Token（如 `GITHUB_PERSONAL_ACCESS_TOKEN`），请在 MCP 配置的 `env` 字段中单独填写（保存后自动掩码显示）。
  - 所有 MCP 工具会自动命名为 `mcp__<server_id>__<tool_name>`，默认 `require_confirm: True`（受 NOCA 弹窗保护），且在「严格只读隔离」模式下会被自动屏蔽。

---

## 8. 本地开发、测试与运维速查表（Runbook）

> **注意**：以下为 Windows PowerShell 5.1 标准命令（使用 `;` 分隔，不使用 bash 的 `&&`）。

### 8.1 首次初始化环境

```powershell
cd D:\简历稿\CUA
python -m venv .venv
& '.\.venv\Scripts\python.exe' -m pip install -e ".[dev]"
```

在项目根目录创建 `.env`（已被 `.gitignore` 忽略，**严禁提交到 Git**）：

```ini
CUA_BASE_URL=https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1
CUA_API_KEY=你的_API_KEY
CUA_MODEL=qwen4-max
CUA_MAX_CONTEXT_TOKENS=256000
CUA_MAX_OUTPUT_TOKENS=8192
```

### 8.2 启动 NuwaWork 本地工作台

```powershell
# 启动 Web 工作台（默认监听 http://127.0.0.1:8765）
& '.\.venv\Scripts\python.exe' -m cua_agent.cli --work-dir '.\.cua_workbench' ui --host 127.0.0.1 --port 8765

# 无浏览器自动弹出模式（后台调试常用）
& '.\.venv\Scripts\python.exe' -m cua_agent.cli --work-dir '.\.cua_workbench' ui --host 127.0.0.1 --port 8765 --no-browser
```

健康自检：访问 `http://127.0.0.1:8765/api/health`，确认 `"ok": true`、SQLite WAL 正常、DuckDB 只读锁定正常。

### 8.3 运行测试与 25 场景评测

```powershell
# 运行全量单元测试（当前 62 项）
& '.\.venv\Scripts\python.exe' -m pytest -v

# 仅运行安全与审计专项回归测试（~2s）
& '.\.venv\Scripts\python.exe' -m pytest tests/test_audit_fixes.py -v

# 运行 25 场景离线冒烟基准（不消耗真实模型 Token）
& '.\.venv\Scripts\python.exe' -m cua_agent.cli eval --output-report outputs/eval_smoke.json

# 运行 25 场景真实模型完整消融实验（读取 .env 配置）
& '.\.venv\Scripts\python.exe' -m cua_agent.cli eval --use-llm --output-report outputs/eval_real_llm.json
```

### 8.4 常见问题排查（Troubleshooting）

1. **任务执行中途异常或想排查历史工具调用**：打开 `.cua_workbench/traces/<task_id>.jsonl`，按时间线记录了全部模型思考、工具入参、记忆压缩和错误信息（原始大观测文本在 `.cua_workbench/obs/<task_id>/`）。
2. **文件写入出错需要一键恢复原件**：在 UI 审批卡片点击「↩ 一键回滚原文件」，或查看 `.cua_workbench/backups/` 下的原件副本与元数据 JSON（含 SHA-256 校验值）。
3. **修改前后端代码后页面没生效**：重启 Python `ui` 进程，并在浏览器按 `Ctrl + F5` 强刷即可（`index.html` 无构建步骤，修改即生效）。
4. **Windows 网络环境推送 GitHub 超时**：通过本地代理执行推送，并务必先检查 `git status --short` 确保未误带 `.env` 或 `.cua_workbench/`：
   ```powershell
   git status --short
   git -c http.proxy=http://127.0.0.1:7890 -c https.proxy=http://127.0.0.1:7890 push origin main
   ```
