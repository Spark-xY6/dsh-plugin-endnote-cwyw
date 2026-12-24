# EndNote 文献库与论文引文助手 (`dsh-plugin-endnote-cwyw`)

[English](README.en.md) · [下载安装包](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/latest) · [版本历史](docs/CHANGELOG.md) · [验收记录](docs/evaluation.md)

用自然语言整理已经在用的 **EndNote 文献库**，写稿时从库里找到支持一句话的 PDF 原页。确认原文后，助手在副本中更新文献库，通过官方加载项将引文写进 **Word**。作者可以继续增删引用、切换期刊样式，接手别人的稿件时也能把引文接回自己的库。

## 核心功能

- **维护长期库**。在限定目录中找到旧库，将新 PDF 或 DOI、PMID、题名名单与已有记录比对。去重前先查已登记的在写稿件，保护正在引用的记录。
- **从原页补引**。按作者、年份或原文短语回到具体页码，把目标句和摘录放在一起核对。修订时可带上旧计划检查沿用的摘录，论断是否成立仍需作者确认。
- **继续改稿**。通过 EndNote 官方 Cite While You Write（CWYW）加载项在 Word 副本中插入可刷新的引文。合作者用不同文献库时按论文身份重新匹配，遇到记录冲突暂停确认。
- **只读检查**。仅有 Word 文件也能排查手打编号、临时引文和带单位的区间。提供已关闭的库时可查附件，空文件和伪 PDF 会单独提示。打开首页只验证可读性，论文内容需另行核对。

## 3 步安装，30 秒上手

**方式一｜通用智能体技能包（推荐：玻尔科学空间 / Codex / Claude Code 等）**
1. 本地复测使用随附的 `endnote-cwyw-skills-0.13.1.zip`。公开版请到 [GitHub Releases](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases) 下载对应版本。
2. 解压得到 `endnote-cwyw` 与 `cite-from-pdfs` 两个文件夹（每个文件夹内直接含 `SKILL.md`）。
3. 放入你的技能目录（如工作空间 `.bohrium/skills/`、`.dsh/skills/` 或 `~/.agents/skills/`），在对话中输入 `/endnote-cwyw` 或 `/cite-from-pdfs` 即可触发。

**方式二｜DSH 命令行插件包**
使用随附的 `dsh-plugin-endnote-cwyw-0.13.1.tgz`，或在仓库根目录运行 `npm pack`。安装其他版本时请替换下方文件名。

```zsh
# macOS
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.13.1.tgz"
```

```powershell
# Windows
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.13.1.tgz').Path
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
