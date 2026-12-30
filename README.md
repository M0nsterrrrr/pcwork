# Cloud PC Office Agent & Task Execution Framework (MVP)

基于《项目三｜云 PC 办公智能体与任务执行框架 V3.0》的两周单人 MVP 实现。

## MVP 裁剪基线与核心亮点

- **交互入口**：纯 Python CLI（[cli.py](src/cua_agent/cli.py)），支持创建任务、回答澄清、多轮改口、查看状态、崩溃对账恢复、取消任务与一键评测。
- **持久化与并发**：精简 7 表 SQLite（WAL + 外键）+ `execution_epoch` 条件围栏 + `effects` 写前记录与崩溃对账状态机（[repo.py](src/cua_agent/storage/repo.py)）。
- **缺失也有依赖**：全量排序目录清单摘要（`directory_manifest_digest`）与 `dependencies` 血缘追踪，补入原本缺失文件即刻失效旧缺件结论（[files.py](src/cua_agent/tools/files.py)、[lineage.py](src/cua_agent/core/lineage.py)）。
- **Windows 本地边界**：Win32 `CreateFileW` 区分 `INPUT_BUSY` / `ACCESS_DENIED` / `INPUT_CHANGED` + 稳定快照复制 + 同卷非覆盖 `MoveFileExW(dwFlags=0)` 发布与复读对账（[files.py](src/cua_agent/tools/files.py)、[publish.py](src/cua_agent/delivery/publish.py)）。
- **受控数据计算**：DuckDB 锁定 `enable_external_access=false` + `lock_configuration=true` + `sqlglot` 只读 `SELECT` AST 白名单校验，支持 `FULL OUTER JOIN`、日期/金额聚合（[query.py](src/cua_agent/tools/query.py)）。
- **评测防作弊口径**：25 场景（C01–C20 + G01–G05）+ B vs B-full 消融 + 3 项核心故障演练，拆分模型首次提议与最终宣告误报率，并严格区分“模型未发起越权”与“策略拦截”（[runner.py](src/cua_agent/eval/runner.py)）。

## 配置 API Key（`.env`）

项目根目录已创建 `.env`（已加入 `.gitignore`，不会提交到 Git），填入你的 `CUA_API_KEY` 即可启用真实模型：

```dotenv
CUA_API_BASE_URL=https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1
CUA_API_KEY=你的API_KEY
CUA_MODEL=qwen-plus
CUA_TIMEOUT_SECONDS=60
```

## 快速命令

```powershell
# 1. 运行全量自动化测试（Day 1 - Day 8 全部单测、独立评分器正反测试、故障演练与 25 场景评测）
.\.venv\Scripts\python.exe -m pytest -v

# 2. 重新生成 6 项目主案例真实脏文件 (.xlsx/.docx/.pdf) 与私有真值
.\.venv\Scripts\python.exe -m cua_agent.eval.fixtures_main

# 3. 通过 CLI 在 6 项目主案例上运行 r1 -> r2 -> r3（加上 --use-llm 即可调用 .env 中的真实模型）
.\.venv\Scripts\python.exe -m cua_agent.cli run --task-id T9001 --source fixtures/dev_main_six_projects/12月交付材料 --output outputs/demo --text "把华东已验收的项目整理一下，有合同和验收单的才打包，缺件另列 Excel。不要改原件，也别发出去。"
.\.venv\Scripts\python.exe -m cua_agent.cli revise --task-id T9001 --text "包里只放验收单，其他不变。"
.\.venv\Scripts\python.exe -m cua_agent.cli revise --task-id T9001 --text "这次有验收单就算齐套。"

# 4. 用独立评分器校验 r1 / r2 / r3 产物
.\.venv\Scripts\python.exe -m cua_agent.eval.oracle --release-dir outputs/demo/T9001-r1 --revision 1
.\.venv\Scripts\python.exe -m cua_agent.eval.oracle --release-dir outputs/demo/T9001-r2 --revision 2
.\.venv\Scripts\python.exe -m cua_agent.eval.oracle --release-dir outputs/demo/T9001-r3 --revision 3

# 5. 启动 NuwaWork 本地 Web 工作台（默认监听 127.0.0.1:8765，支持本机工作空间选择、12 家模型配置、实时思考流、三层记忆压缩与联网检索）
.\.venv\Scripts\python.exe -m cua_agent.cli ui --port 8765

# 6. 一键运行 25 场景评测 + B vs B-full 消融 + 3 项核心故障演练（加 --use-llm 跑真实模型实验）
.\.venv\Scripts\python.exe -m cua_agent.cli eval --output-report outputs/eval_report.json
```
