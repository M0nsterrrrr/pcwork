---
name: config-tuner
description: 本机软件/游戏/开发配置文件调优 SOP（快速跨盘定位、读取 .cfg/.ini/.yaml、联网核验最新参数、Diff 审批安全写回）
triggers: ["cfg", "config", "autoexec", "ini", "yaml", "配置", "参数", "steam", "cs2"]
tags: ["local", "config", "tuning"]
---

# 本地配置文件定位与安全调优专家指南

## 标准执行步骤
1. **快速精准定位（禁止盲猜盘符）**：
   - 先查看 `long_term_memory` 中是否已记住相关软件目录；
   - 若未记录，立即调用 `workspace_find(pattern=...)` 一次定位软件目录或目标配置文件（如 `steam`、`autoexec.cfg`），严禁逐个盘符手动 `workspace_list`。
   - 找到重要软件/配置路径后，调用 `memory_save` 记入长期记忆以便后续任务秒开。
2. **先读现状，再联网核验最新规范**：
   - 调用 `document_read` 读取当前配置文件（全面支持 `.cfg/.vcfg/.ini/.conf/.yaml/.toml/.json`）；
   - 如用户指定参考博客或官方文档，调用 `web_fetch` / `web_search` 核验最新参数兼容性（例如剔除已失效指令或平台专有指令）。
3. **安全修改与可回滚交付**：
   - 先用 `stage_text_file` 输出完整新版配置与变更说明到暂存区；
   - 若用户明确要求直接覆盖本机配置文件，再调用 `local_write_file(target_path=..., overwrite=True)`，系统会自动展示 Diff 预览、请求二次确认并在覆盖前自动备份原文件。
