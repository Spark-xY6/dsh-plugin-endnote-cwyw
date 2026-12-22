# EndNote 文献库与论文引文助手 (`dsh-plugin-endnote-cwyw`)

[English](README.en.md) · [完整流程](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [验收记录](docs/evaluation.md)

合作者发来带 EndNote 活引文的 Word 稿，但你们的文献库编号不同；或者稿件需要根据本地 PDF 补引文。这个插件会先核对论文身份和原页依据，再在独立副本上生成可继续编辑的 Word 与配套 `.enl + .Data`。

交接检查会分别说明：引文是否对应目标库中的论文、哪些 PDF 确实存在、哪些附件有独立源文件作依据，以及哪些 Word 操作实际测试过。源稿、源库和源 PDF 保持不变。

同一项目可以长期使用同一个库和索引。以后回来找文献，先搜索已有的全文、内容卡片和引用历史；维护时优先保留 Word 真正引用的记录，未引用的重复项保留最大 ID。经过核验的去重对应关系会留存，旧稿缺少记录时可追查并在副本上修复。

## 0.12.0 30 秒零门槛上手：合成样例体验、按材料分流体检与一页式确认单

第一次试用不需要准备全套 `.enl`、PDF 或配置，也不必先装齐桌面扩展依赖（纯 Python 标准库就能启动）。按你手头现在有的东西直接开口：

| 手头有 | 直接复制这一句发给助手 | 自动做完什么（只读不改原件） |
| --- | --- | --- |
| 还没准备文件，想先试 30 秒 | “用 endnote-cwyw 跑一下 30 秒内置体验样例，生成确认单给我看” | 零外部依赖合成“合作者改乱的 Word + 示例库”，展示 `[99]` 误打号、临时标记、样式变化与缺 PDF 效果 |
| 只有一篇 Word | “用 endnote-cwyw 先别改原稿，只读体检这篇 Word 并顺便找附近可能对应的 EndNote 库” | 分列真活引文、临时标记、疑似手打号（保护 `95% CI [1, 2]` 与 `values[3]`），并在附近有限范围找出 `.enl` 供你点选认领 |
| 改前、改后两稿 | “用 endnote-cwyw 对照旧稿和新稿，看看每条引文现在怎么显示，有没有脱节或丢图” | 按内嵌论文一一配对改前/改后显示，保留重复出现位置，并核对图片媒体无丢失 |
| Word 和 `.enl` 文献库 | “用 endnote-cwyw 只读核对这篇 Word 和这个库，生成一页式确认单” | 校验活引文是否绑定库内同篇论文（防止同号异文）及内部 PDF 完整度；若 EndNote 正开着，先出 Word 清单并提示保存退出后再读库 |

体验完成后工具会输出独立离线的一页式 **`report.html` 交互确认单**（含搜索/筛选与“点一下复制回复给 AI”按钮）以及 **`report.md`** 和 **`report.json`**，原稿与原库全程零字节改动（可通过 `inputs_unchanged` 核验）。

在插件根目录一键运行 30 秒体验（Windows / macOS 通用）：

```powershell
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --demo --out-dir ../endnote-demo-out
```

只记一条窗口原则：**纯查 Word 不用关软件；需要读闭库快照或脚本自动写库时，才需要先把 EndNote 正常保存并关闭（只保留一个窗口操作）。** 详细边界见[混合引文排查说明](skills/endnote-cwyw/references/citation-review.md)和[新手首次找库说明](skills/endnote-cwyw/references/first-use.md)。

## 0.11.0 改稿后，哪些引文还会跟着 EndNote 更新？

合作者在两处活引文旁加了一句“另见文献 [99]”。原来的论文依然能和文献库对上。现在交接时会单列疑似手打的 `[99]`，给出段落、附近文字和下一步。请先确认引用哪篇论文，或确认它只是普通数字。插件不会据此绑定库内第 99 条记录。

| 手头有 | 可以直接说 | 能查到什么 |
| --- | --- | --- |
| 只有 Word | “先别改稿，帮我找不会跟着刷新的编号。” | 分列活引文、临时标记和疑似手打号，表格标到行和单元格 |
| 改前、改后两稿 | “换样式后，帮我看看原来那两篇现在怎么显示。” | 对照能唯一匹配的引文，重复引用逐处保留，不确定的单列 |
| Word 和文献库 | “交接前帮我核对这篇稿子和这个库。” | 继续核对库身份、记录、附件。疑似手打号进入待确认清单 |

在插件根目录运行只读检查。第二份稿件可通过 `--base earlier.docx` 指定。报告可能含原文片段和库标识，请留在本机。

```powershell
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/audit_cwyw_docx.py --docx draft.docx --review-only --report review.json
```

检查覆盖正文和普通表格中的常见方括号及数字上标。公式、脚注编号、文本框和作者年份制纯文本需要另查。识别可能漏掉或误报数字。完整审计遇到待确认项显示 `REVIEW`，退出码为 2，必要检查失败仍为 `FAIL`。详见[结果说明和自动化兼容性](skills/endnote-cwyw/references/citation-review.md)。

## 0.10.0 支持 Mac 版 Word 与 EndNote

两项技能现在可以调用 Mac 版 EndNote 和 Word。插件在库副本里添加缺少的期刊论文，随库保存 PDF，用官方 Cite While You Write 加载项生成引文，保存并重开 Word，再核对文献身份、编号和样式。也修复了 Annotated 样式将摘要段误计为另一篇文献的问题。

[Mac 使用说明](skills/endnote-cwyw/references/macos-cwyw-workflow.md)涵盖所需权限、命令和异常处理。请先保存并关闭其他稿件和文献库。Word 可能要求确认匹配，需核对库名、编号及题录。超时后先检查原任务。0.10.0 是研究插件版本，官方加载项随 EndNote 提供。

在 Mac 版 Word 16.110.2 和 EndNote 2025.4.1 的示例副本上已验证 APA 7th、Annotated、Nature、PDF 补引、去重复用和重开。其他版本、复杂分页和 Windows 桌面操作未在本轮重测。

## 0.9.0 历史记录

在既有持久索引上增加作者搜索、`any/all/phrase` 匹配、作者与年份过滤，以及带物理页码、PDF 哈希和原文位置的检索片段。默认宽搜索保持不变；旧 PDF 或旧卡片不作为当前页证据。原生格式宏失败不再自动重试或恢复保存，只有本次 Word 进程正常退出并通过保存后检查才发布候选。

本轮 **217 项 Python、2 项 DSH 测试通过**。同一公开库的 8 个预设精确查找任务由 v0.8.0 的 0/8 提升至 8/8（只限这组新增能力任务，不代表旧版无法搜索）。真实 Word 完成 2→1→2 与最终只读重开；三个阶段的冻结库身份和图片检查通过。另一次社区构造字段重试虽正常显示编号，却产生记录号 0；本插件检查阻止了发布。

![v0.9.0 真实 Word 导出页面](docs/images/native-v090.png)

[本轮实测、来源和未验证范围](docs/native-v090-validation.md)。没有大库速度、真人上手或普遍模型优势结论。旧解析来源升级后可能需要刷新并重新阅读卡片；已提交的 COM 调用不能被超时强行取消。原生导入的实际运行沿用下方 v0.8.0 历史证据，本轮仅重跑相关离线回归。安装包验证通过与应用已安装状态分别报告。

## 0.8.0 历史：原生导入统一排队，补齐全链路验收

既有书目导入器现在通过 `endnote_submit_import` 进入同一个持久 MCP 队列，与 Word 格式化共享任务状态、冻结输入和中断恢复。候选接受会交叉核对 `.Data` 文件树、ENW、before/回读快照、实时数据库、输入到新增 ID 的映射；共享导入路径还会逐行保护 active 与 Trash 旧记录。索引写锁改为真实 OS 字节锁，并用第二个 Python 进程验证互斥。

![v0.8.0 最终稿经 Word 只读重开后导出的真实预览](docs/images/native-v080-author-date.png)

在 Word 16 / EndNote 21 的公开副本上，当前版本通过 **206 项 Python、2 项 DSH 测试**。真实 MCP 导入任务经重启从 `queued` 到 `succeeded`，活跃记录 190→192，只新增 2470/2471；排队后 manifest 或 `.Data` 变化均在启动 Office 前阻断。标签为“确定”的备用弹窗路径已实测，只投递一次点击。当前版本还重新完成删引文→官方刷新→重插→只读重开，最终 2 引文、2 条书目、无临时引文，普通页脚 `PAGE` 域显示为 `Page 1`。两篇文献均建立并复用全页全文卡片，新进程检索不更新索引行。

这些结果只覆盖本次环境和小型样例；候选导入成功不等于主库发布，静态 PASS 也不代替 Word 或视觉检查。0.7.0 的 177 项测试和原生接口结果保留为历史，不并入本轮计数。[完整 v0.8.0 实测与边界](docs/native-v080-validation.md) · [机器总回执](docs/native-v080-evidence.json) · [队列与人工恢复](skills/endnote-cwyw/references/native-jobs.md) · [MIT 来源归因](THIRD_PARTY_NOTICES.md)

## 不知道文献库在哪，也可以直接开始

可以直接说：“帮我维护这篇论文的引用，我不知道 EndNote 库放在哪里，也不太会打开。”助手会先查已有登记；找不到时，在相关文件夹有限范围查找，再让你认名称或选数字。`.enl` 是要打开的文件，`.Data` 是要一起保留的文件夹，不需要自己进入它找数据库。

已确认的长期库下次继续用。有多个副本时会解释区别，不按日期或大小猜主库。需要手动操作时，只给当前几步和实际路径，完成后继续核对。新功能包含只读找库工具与[首次使用说明](skills/endnote-cwyw/references/first-use.md)；它不会自动选库、创建空库或搬动文件。

0.6.0 已通过 158 项 Python 测试（其中 19 项新增找库测试）与 2 项插件加载测试。公开样例首次发现 1 个候选，按项目登记返回时扫描条目为 0；8 个输入文件保持不变。真实 Windows 目录链接也被跳过。未开展真人上手或放弃率测试。[本轮实测](docs/onboarding-validation.md) · [机器回执](docs/onboarding-evidence.json)

## 0.5.0 已有结果：让下一次维护能接着上一次继续

固定主库、增量索引、全文内容卡片和去重历史一起保存。确认不同的同名论文也会留下核对依据；记录变化后自动重新检查。给出 DOI、PMID 或题目名单时，可先获取 EndNote 能导入的书目，再按需要寻找全文。

![本次真实库同步与五组待核对项的检查结果](docs/images/maintenance-showcase.png)

本次真实库有 1,020 条活跃记录，重复同步复用了全部 3 份已登记稿件的扫描。5 组待核对项中，3 组经 PubMed 确认为不同出版记录并保存结论；另 2 组因 4 个库内附件缺失继续保留。拟删除 0 条。**图为本次运行回执报告截图。**

![以 PMID、DOI 和题名准备同一篇文献书目的实测](docs/images/batch-showcase.png)

同一篇公开论文的 3 种输入得到 1 条标准化书目，保留 20 位作者及顺序；离线重跑全部使用缓存。原始 NBIB 与 XML 补充后的 RIS/ENW 分别保留。这次没有下载全文或执行原生导入。[完整实测说明](docs/maintenance-validation.md) · [机器可读结果](docs/maintenance-evidence.json)

- [长期维护与去重](skills/endnote-cwyw/references/persistent-library.md)：固定路径、增量复用、文稿保护、去重收据和失效引文修复。
- [全文内容卡片](skills/endnote-cwyw/references/knowledge-cards.md)：有全文就读全文，保存论点、方法、限制和页码；没有全文才使用明确标注的题目/摘要。
- [名单批量入库](skills/endnote-cwyw/references/batch-bibliography.md)：题目、DOI、PMID 或 NBIB 转成可导入书目，先去重再加入候选库；全文下载权限不会成为书目入库的前提。
- [可选 qualify 引文规范](skills/endnote-cwyw/references/qualify-citations.md)：修订中默认暂不优化显示格式，首次询问后保存选择，终稿再处理会被 EndNote 更新覆盖的调整。
- [接口与备用操作](skills/endnote-cwyw/references/interface-map.md)：优先复用数据库快照、OOXML、Word COM 和现有原生接口；computer-use 用于必要的界面步骤。
- [没有 computer-use 时的人工接续](skills/endnote-cwyw/references/manual-handoff.md)：助手先完成可自动处理的部分，再给出准确文件路径、最少操作和明确交回点；用户做完界面步骤，助手核对结果并继续。

## 模型不会操作桌面，也能接着做

遇到必须点击的步骤，助手会具体说明：打开哪个 `.enl`、怎样选择已有库、哪个提示需要处理，以及看到什么状态后可以交回。需要用户导入或更新 Word 时，也会先备好候选文件，说明使用的过滤器或引文样式、预期结果和保存位置。

交回点要说清楚：人工在 Word 中刷新时，指定库保持打开直到更新并保存；重新启动自动格式化则先正常退出 EndNote，由脚本打开指定库。用户回复完成后，助手先核对文件和记录再继续，避免重复导入。完整步骤见[人工接续说明](skills/endnote-cwyw/references/manual-handoff.md)。

![保持指定样例库打开后，在 Word 中更新并保存的原生实拍](docs/images/manual-handoff-word.png)

2026-12-06 在 191 条记录的样例库和 Word 副本上，两条接续路线均完成：2 个真实引文、2 条书目、0 个临时引文，论文身份与库关联核对通过。还测到一个反例：未先打开匹配库，编号外观仍正常，但保存的库记录关联为空；打开正确库后再次刷新恢复。步骤由助手执行，未开展真人可用性实验；关闭文件选择对话框已实测，推广弹窗未出现。样例既有附件问题仍使静态整体交接保持 `REVIEW`。[完整实测与原图](docs/manual-handoff-validation.md) · [机器可读证据](docs/manual-handoff-evidence.json)

## 能帮你做什么

- **接续不同文献库的稿件。** 同一个 `#60` 在两个库里可能代表不同论文。插件按 DOI、PMID 和题名/作者/年份核对身份，再经官方 EndNote CWYW 重绑副本中的引文。
- **补引文前查看原页。** 列出目标句、物理 PDF 页码、原话摘录，以及复用或新增记录的决定。摘录出现在哪一页由程序核对，是否支持句子仍需结合论文内容判断。
- **交付可追溯的文稿与库副本。** 新导入 PDF 挂到对应记录；既有附件分别报告“链接保留”“文件存在”和“与独立源 PDF 一致”。原本缺失的附件会被列出，不会被称为已补齐。
- **检查固定主库项目。** 可配置长期使用的主库、需要保护的稿件和分组，检查候选库是否保留对应记录。默认不写回主库，也不执行全库去重；[主库与交接流程](skills/endnote-cwyw/references/handoff-and-master-library.md)说明了各副本的角色。

![历史隔离案例中的跨库重绑与引文编辑](docs/images/collaborator-handoff-showcase.png)

图中数字来自历史隔离案例，不是当前版本的重新验收。各项证据的版本和范围见[验收记录](docs/evaluation.md)。

## 引文核验与历史原生证据

静态审计会解析内嵌记录，拒绝空元数据；给出冻结数据库快照时，核对库 ID、活跃记录及论文身份。提供原始 DOCX 时，媒体新增、丢失或字节变化会影响保护检查，而不只是出现在差异列表里。允许修改的包成员可逐项声明。

报告将结构、身份、媒体保护、Word 格式化、重开、删除后刷新与重插分别列出。静态检查的 `PASS` 只覆盖实际请求的检查；未运行的原生 Word 操作标为 `UNVERIFIED`。历史桌面结果保留原版本归属，不沿用为新版通过。

## 怎么用

只读 30 秒体验、混排筛查、两稿对照与有限找库**只需 Python 3.10+ 标准库**，无需先安装 Word、EndNote 或第三方 Python 包。仅在做原生写库与官方格式化时，才需要 macOS 或 Windows、Microsoft Word、EndNote Desktop、官方 CWYW 加载项及 `lxml` / `python-docx` 等环境。下载 [0.12.0 安装包](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.12.0)（含深势插件包 `.tgz` 与 Codex/Claude Code 技能压缩包 `endnote-cwyw-skills-0.12.0.zip`），或在仓库根目录运行 `npm pack`，再用下面的命令安装：

**macOS（深势插件包）**

```zsh
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.12.0.tgz"
```

**Windows（深势插件包）**

```powershell
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.12.0.tgz').Path
```

**通用智能体技能包（Codex / Claude Code / 其他 Agent CLI）**：下载同页提供的 `endnote-cwyw-skills-0.12.0.zip`，解压后将里面的 `endnote-cwyw` 与 `cite-from-pdfs` 两个文件夹放入你的本地技能目录（例如 `~/.agents/skills/`），即可直接触发。

安装后第一句就可以发：“**用 endnote-cwyw 跑 30 秒体验样例，或者只读体检我手头这份 `.docx`**”。真实项目维护时，把稿件、PDF 文件夹或 `.enl` 路径发给 AI 即可；进行原生库操作前，先正常保存并关闭 EndNote。

| 你要做的事 | 可以这样说 |
| --- | --- |
| 30 秒零门槛首试 | “用 endnote-cwyw 跑一下内置 `--demo` 体验样例，生成确认单给我看它能查出什么问题。” |
| 只读筛查与找库 | “用 endnote-cwyw 先别改原稿，只读体检这篇 `draft.docx`，顺便帮我找附近的 `.enl` 文献库。” |
| 合作者跨库续写 | “用 endnote-cwyw 和 cite-from-pdfs 核对《交接稿.docx》与 MyLib.enl 的文献身份，在副本上重绑，补入 Papers 中确认过的文献与 PDF。” |
| 先看补引方案 | “先列出目标句、PDF 页码摘录、复用和新增记录，再按已授权范围完成。” |
| 寄出前检查 | “检查这份 Word 与配套库是否对应，列出缺失附件，并与我提供的源 PDF 比较。把静态检查和实际 Word 测试分开报告。” |
| 固定主库项目 | “按项目配置检查候选库，保护指定稿件的已引记录和分组；保留主库原路径，先给检查结果。” |
| 接着维护已有库 | “先读取这个项目已有的索引、内容卡片和核对结论，只更新变化；有全文的论文必须基于全文建立内容卡片。” |
| 名单批量入库 | “把这批 DOI/题目全部加入固定 EndNote 库；先获取 NBIB 或 RIS/ENW，核对身份和重复项，暂时没有全文的也先完成书目入库。” |
| 静态引用转活域 | “核对每条参考文献，在副本上将静态编号转换为官方 EndNote CWYW 引文。” |

[排障与命令](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [交接与固定主库](skills/endnote-cwyw/references/handoff-and-master-library.md) · [历史基准对比](docs/comparison.md) · [同类方案](docs/landscape.md) · [MIT License](LICENSE)
