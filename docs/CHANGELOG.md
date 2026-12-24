# 版本迭代记录（Changelog）

> 各版本技术实测数据均仅适用于对应版本及指定隔离样例；完整证据与限制边界见[验收记录](evaluation.md)。

## v0.13.1（2026-12-24，互测修复）

- 中英文首页新增可直接交给本地 AI 助手的双技能安装请求。保留通用 ZIP 和本地插件 TGZ，新增玻尔本地工作区 `EndNote-Start.zip`，并为每次只能安装一个技能的本地工具提供两个分包。两个技能需要一起安装到同一目录下。
- 快速体检和独立交接审计增加附件内容检查。空文件、改名的文本和明显截断的文件会被标出。有 PyMuPDF 时还检查被引附件的首页能否读取，论文内容与题录是否相符仍需核对。内置演示库已补充分组表和可读取的单页示例。
- 紧贴英文正文的编号（如 `published data[3]`）进入待确认列表，明确的数组访问继续过滤。离线确认单复制失败时可直接选中文字。输出目录受限时提供示例路径。
- 补引预演区分“找到目标句和摘录”与“证据支持论断”。高度相似句中的局部替换会提示复核。传入 `--previous-plan` 还可发现改句后沿用旧摘录的条目。写库前重复检查。

## v0.13.0（2026-12-23）

- 跨库重绑保留源号和目标号。`ready.json` 标明临时引文仍需刷新，原生刷新并核验通过后，`audit.json` 将准备状态存入 `preparation_stage`，把当前 `delivery_stage` 更新为 `FORMATTED_AND_AUDITED`，同时记录剩余临时引文数。
- Windows 版 Word 16 与 EndNote 21 在隔离样例中完成首次写入、重开刷新、删引、重插和 Nature → APA 7th → Nature 切换。正文引文与文末书目数量均按预期呈 2 → 1 → 2 变化。此版本未复测 macOS 桌面应用。
- Windows 缺少 CWYW 加载项注册时，体检会提示补齐组件。解压通用 ZIP 后可将报告写到技能目录旁，遇到其他进程已写入的同名文件时停止。新增包版本、锁文件、技能说明与体检版本一致性检查。

- 修复 `citation_review.py` 漏检波浪号范围编号（`[22~25]`、`[22～25]`、`〜`、`∼`、`―`）的问题，并新增带物理量纲数值区间（如 `[2, 5] m/s`、`[15~25] °C`）低置信度单列（`low_confidence_candidates`）：降低优先级且保留人工确认入口，不自动删除；紧邻 `文献`/`参考文献`/`Ref.` 等明确引文提示词的标记仍保留在高优先级 `candidates` 中。
- 优化 `quickstart.py` 与 `doctor.py`：在 `probe_capabilities()` 与环境自检中实际导入校验 `win32gui`、`win32file`、`win32api` 等 `pywin32` 原生模块；在 `report.html` / `report.md` / `report.json` 单列带量纲低置信度区间并补充半成品阶段提示（检测正文已是临时标记而文末仍保留旧 `ADDIN EN.REFLIST`，以及 `--base` 中跨库源记录号到目标库记录号的对应关系）。
- 优化 `audit_handoff.py`、`rebind_cwyw.py`、`library_registry.py` 与 `sync_to_endnote.py`：区分“附件字节不同但论文身份一致”与“论文身份不符”；在 `ready.json`、`audit.json` 与 `prepare-repair` 回执中显式保留源/保留号映射、去重历史来源（`dedup_provenance`）与半成品阶段标记；在 Windows 受限环境下 `library_registry.write_json` 改用 `os.rename` 避免硬链接权限失败；对齐 `format_ris_entry` 的 `PMID`（`AN`/`UR`）与 en-dash 页码拆分；补充安装后自检与混排直达命令。
- 修复 PDF 署名中的单位编号、通讯作者及现地址符号可能导致第一作者被略过的问题。保留作者次序，遇到无法可靠解析的混合署名时暂停该项导入。
- 重新索引会刷新旧版作者解析缓存并保留 PDF 编号。索引单列待复核条目，新增候选不再包含冲突项。最终新增文献数以导入预演为准。

## v0.12.0（2026-12-22）
- 新增零第三方依赖 `skills/endnote-cwyw/scripts/quickstart.py`（纯 Python 3.10+ 标准库）：支持 `--demo`（30 秒合成合作者改乱稿 + 独立示例库沙箱）及 `--docx` / `--base` / `--enl` 按手头材料自动分流体检。
- 自动在有限目录检索候选 `.enl` 库，检测到 EndNote Desktop 运行时安全延后数据库读取（`DEFERRED_ENDNOTE_OPEN`），输出单文件离线交互确认单 `report.html`（筛选、搜索、一键复制回复模板）与配套 `report.md` / `report.json`（含 `inputs_unchanged` SHA-256 防改校验）。
- 同步提供 Codex / Claude Code / 通用工作空间解压即用压缩包 `endnote-cwyw-skills-0.12.0.zip` 与 DSH 插件包 `dsh-plugin-endnote-cwyw-0.12.0.tgz`。

## v0.11.0（2026-12-21）
- 新增混合引文静态排查与改稿对照（`skills/endnote-cwyw/scripts/audit_cwyw_docx.py --review-only` 及 `--base`），在同一份 Word 中分别定位真活引文（`ADDIN EN.CITE`）、未格式化花括号临时标记及疑似手打编号（含表格精确行/列与上标），同时过滤 `95% CI [1, 2]`、`values[3]` 等常见误报；不将纯数字猜测绑定为库内记录 ID。详见[混排排查说明](../skills/endnote-cwyw/references/citation-review.md)。
- 在 Windows（Word 16 / EndNote 21）隔离副本上完成原生删引、重插、重开与换样式实测。

## v0.10.0
- 新增 macOS 原生工作流支持（`Word` + `EndNote Desktop` + 官方 CWYW 加载项），包含预检、Apple 事件调用、`Annotated` 样式按题名/年份计数、PDF 补引与重开校验。在 Mac 版 Word 16.110.2 / EndNote 2025.4.1 示例副本上验证 APA 7th、Annotated 与 Nature 样式；详见[Mac 版使用说明](../skills/endnote-cwyw/references/macos-cwyw-workflow.md)。

## v0.9.0
- 持久全文索引升级：新增作者检索、`any/all/phrase` 匹配、作者/年份预过滤及带物理页码与 PDF 哈希的原文摘录；原生格式化失败不再自动重试恢复，须原 Word 进程正常退出并通过保存后审计方可发布。
- [实测详情与适用范围](native-v090-validation.md) · 通过 217 项 Python 与 2 项 DSH 测试。

## v0.8.0
- 书目导入接入统一持久 MCP 队列（`endnote_submit_import`），与 Word 格式化共享排队任务状态、OS 字节写锁、冻结输入防篡改与中断恢复。
- [完整 v0.8.0 实测与边界](native-v080-validation.md) · [机器总回执](native-v080-evidence.json) · [排队与人工恢复](../skills/endnote-cwyw/references/native-jobs.md)。

## v0.7.0 · v0.6.0 · v0.5.0
- **v0.7.0**：任务队列序列化、样式前置应用与三条社区采纳路线人改核定（[真实接口验证](native-interface-validation.md) · [人改记录](community-human-review.md)）。
- **v0.6.0**：不知道 `.enl` 库藏在哪时从项目目录有界查找与三步认领（[首次找库实测](onboarding-validation.md) · [机器回执](onboarding-evidence.json)）。
- **v0.5.0**：长期固定主库维护、1,020 条活跃题录增量复用、全文知识卡片、DOI/PMID/题名批量书目准备与无桌面自动化时人工接续（[长期维护实测](maintenance-validation.md) · [人工接续实测](manual-handoff-validation.md) · [同类方案对比](comparison.md)）。

## v0.4.0 · v0.1.1 · v0.1.0
- **v0.4.0**：独立只读交接审计 `audit_handoff.py`、媒体与固定主库配置核对、源 PDF 逐字节校验（详见[验收记录](evaluation.md)）。
- **v0.1.1 / v0.1.0**：初版 PDF 原页证据补引、官方 CWYW 真活引文生成、目标库窗口绑定及基础回滚回归。
