# EndNote 文献库与论文引文助手 (`dsh-plugin-endnote-cwyw`)

[English](README.en.md) · [下载安装包 v0.13.0](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.13.0) · [版本历史](docs/CHANGELOG.md) · [验收记录](docs/evaluation.md)

面向科研写作的 **Windows / macOS** 双端助手，打通 **EndNote 长期理库 → 本地 PDF 原页核验与插引文 → 合作者异库 Word 稿重绑与混排排雷** 全流程。所有修改均在隔离副本上执行，生成可继续在 Word 里增删、投稿一键切换期刊格式的**真活引文**（官方 EndNote CWYW 域），原论文、原库与源 PDF 全程保持零改动。

## 核心功能

- **长期理库与精准翻文献**：忘了 `.enl` 放在哪也能在指定目录有界找出；支持把本地 PDF 文件夹或 DOI / PMID / 题名名单去重入库（护住正在写论文里已引用的记录，绝不误删），按作者、年份或原文话术直接定位到 PDF 物理页码与正文卡片。
- **按 PDF 原页补插“真活引文”**：插入前先预演目标句、PDF 物理页与原话摘录，确认后再通过官方 EndNote CWYW 加载项写入副本；支持把静态数字转为真活域，交回的 Word 在 Win / Mac 上可随时切为 Nature、APA 7th、Annotated 等格式并重开不散架。
- **合作者异库续写与混排排雷**：接手他人 Word 稿时按论文身份自动重绑（解决“同一个 `#60` 代表不同论文”的问题）；同时一并揪出不随 EndNote 更新的手打编号 `[99]`（含 `[22~25]` / `[22～25]` 波浪号范围）、未格式化临时标记 `{...}` 与缺 PDF 附件，故意放行 `95% CI [1, 2]`、`values[3]` 等常见非引文数字，并将 `[2, 5] m/s` 等带量纲区间单列低置信度确认（绝不自动删除）。
- **零门槛开试与副本安全底线**：首次接触不必配齐桌面环境——仅凭 Python 3.10+ 标准库即可先跑 **30 秒内置体验样例** 或只读筛查任意 `.docx`，输出可离线打开、点按钮复制回复的一页式 HTML 体检单；写库操作统一排队、出错即停，绝不交假稿。

## 3 步安装，30 秒上手

**方式一｜通用智能体技能包（推荐：玻尔科学空间 / Codex / Claude Code 等）**
1. 前往 [GitHub Release v0.13.0](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.13.0) 下载 `endnote-cwyw-skills-0.13.0.zip`（与仓库逐字节一致）。
2. 解压得到 `endnote-cwyw` 与 `cite-from-pdfs` 两个文件夹（每个文件夹内直接含 `SKILL.md`）。
3. 放入你的技能目录（如工作空间 `.bohrium/skills/`、`.dsh/skills/` 或 `~/.agents/skills/`），在对话中输入 `/endnote-cwyw` 或 `/cite-from-pdfs` 即可触发。

**方式二｜DSH 命令行插件包**
下载同页的 `dsh-plugin-endnote-cwyw-0.13.0.tgz`（或在仓库根目录运行 `npm pack`）后安装：

```zsh
# macOS
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.13.0.tgz"
```

```powershell
# Windows
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.13.0.tgz').Path
```

**装好后直接发一句就能用：**

| 你手头有 / 想做的事 | 直接复制发给助手 |
| --- | --- |
| 还没准备文件，想先试 30 秒 | “用 endnote-cwyw 跑一下 30 秒内置体验样例（`--demo`），生成一页式确认单给我看。” |
| 按本地 PDF 给论文补真活引文 | “用 cite-from-pdfs 为《论文.docx》预演补引，PDF 在 `Papers`，库是 `MyLib.enl`，先列原页摘录再写入副本。” |
| 合作者发来异库稿 / 查手打编号 | “先别改原稿，用 endnote-cwyw 只读核对《交接稿.docx》与 `MyLib.enl`（不知道库在哪就帮我找附近的 `.enl`），标出手打编号、样式变化和缺 PDF。” |
| 名单批量入库（DOI / PMID / 题名） | “把这批 DOI / 题目加入固定 EndNote 库；先导出 NBIB / RIS 去重核对，有全文的再补卡片与 PDF。” |
| 长期维护同一项目文献库 | “先读取这个项目已有的索引、内容卡片和保护名单，只更新变化，保护已引记录。” |

也可以在插件根目录（或已安装技能目录 `<skill-dir>`）用纯 Python 标准库直接完成安装后自检与混排筛查（Windows / macOS 通用，无需启动 Word / EndNote，也无需全盘搜索）：

```powershell
# 1. DSH 插件挂载自检（如通过 DSH 安装）与对话触发词：/endnote-cwyw 或 /cite-from-pdfs
dsh plugin --profile web list

# 2. 30 秒零依赖体验样例（输出离线 report.html）
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --demo --out-dir ../endnote-demo-out

# 3. 混排稿直接排查（一页式 HTML 体检单 或 纯 JSON 候选清单）
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --docx draft.docx --out-dir ../endnote-triage-out
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/audit_cwyw_docx.py --docx draft.docx --review-only --report ../review.json

# 4. 原生 Word + EndNote + pywin32（含 win32gui / win32file / win32api）桌面环境自检
conda run -n base python -B -X utf8 skills/cite-from-pdfs/scripts/doctor.py
```

**环境与窗口只记一条：**
- **30 秒体验、混排筛查、两稿对照与找库**：只需 **Python 3.10+ 标准库**，免装第三方依赖、无需启动 Word 或 EndNote。
- **原生写库、插引文与换期刊样式**：需安装 Microsoft Word、EndNote Desktop（含官方 CWYW 加载项）与 [requirements.txt](requirements.txt) 依赖（Windows 另需 `pywin32`）；脚本自动操作前**先正常保存并关闭 EndNote**（遇到无法自动点击桌面时，助手也会改为清晰的[人工接续步骤](skills/endnote-cwyw/references/manual-handoff.md)）。

## 进阶指南与边界

- **文档索引**：[新手找库与三步引导](skills/endnote-cwyw/references/first-use.md) · [补引、持久索引与排障](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [Mac 版工作流](skills/endnote-cwyw/references/macos-cwyw-workflow.md) · [交接与固定主库](skills/endnote-cwyw/references/handoff-and-master-library.md) · [混排排查兼容边界](skills/endnote-cwyw/references/citation-review.md) · [人工接续规范](skills/endnote-cwyw/references/manual-handoff.md) · [版本历史](docs/CHANGELOG.md) · [同类方案](docs/landscape.md) · [MIT License](LICENSE)
- **验证范围**：v0.13.0 在 Windows 的 Word 16 和 EndNote 21 上用隔离样例验证了写入、重开刷新、删除和重插。引文与书目条数同步从 2 变为 1，再回到 2，并完成了 Nature → APA 7th → Nature 切换。macOS 桌面样例上次实测为 v0.10.0。只读体检覆盖已检查的正文与常规表格域，脚注、尾注、文本框、公式、纯文本作者—年份引文及论文是否支持具体论断仍需人工复核。
