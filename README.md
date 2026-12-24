# EndNote 文献库与论文引文助手 (`dsh-plugin-endnote-cwyw`)

[English](README.en.md) · [下载安装包](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/latest) · [版本历史](docs/CHANGELOG.md) · [验收记录](docs/evaluation.md)

用自然语言整理已经在用的 **EndNote 文献库**，写稿时从库里找到支持一句话的 PDF 原页。确认原文后，助手在副本中更新文献库，通过官方加载项将引文写进 **Word**。作者可以继续增删引用、切换期刊样式，接手别人的稿件时也能把引文接回自己的库。

## 核心功能

- **维护长期库**。在限定目录中找到旧库，将新 PDF 或 DOI、PMID、题名名单与已有记录比对。去重前先查已登记的在写稿件，保护正在引用的记录。
- **从原页补引**。按作者、年份或原文短语回到具体页码，把目标句和摘录放在一起核对。修订时可带上旧计划检查沿用的摘录，论断是否成立仍需作者确认。
- **继续改稿**。通过 EndNote 官方 Cite While You Write（CWYW）加载项在 Word 副本中插入可刷新的引文。合作者用不同文献库时按论文身份重新匹配，遇到记录冲突暂停确认。
- **只读检查**。仅有 Word 文件也能排查手打编号、临时引文和带单位的区间。提供已关闭的库时可查附件，空文件和伪 PDF 会单独提示。打开首页只验证可读性，论文内容需另行核对。

## 让本地 AI 助手一次安装两个技能

如果你的助手能访问 GitHub 并在本机安装技能，直接复制下面这段话。无需手动下载或寻找技能目录。

```text
请从 https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw 的 v0.13.1 版，把 skills/endnote-cwyw 和 skills/cite-from-pdfs 一起装到你的用户级技能目录。先检查两个目录，遇到重名就暂停，不要覆盖。装好后只运行内置演示，给我看确认单。
```

安装后新开一个对话，搜索 `endnote-cwyw` 和 `cite-from-pdfs`。前者检查 Word 引文、管理文献库，后者根据 PDF 原页补引。**两个目录需要放在同一层**，它们会相互调用。内置演示只用合成稿件，需要 Python 3.10 或更高版本，无需 Word 或 EndNote。

## 其他安装方式

以下方式任选一种。已经在用插件的用户可以继续使用。

### 在玻尔打开现成的本地工作区

1. 下载 [EndNote-Start.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/EndNote-Start.zip)，解压到新位置。
2. 在玻尔·科学空间桌面端新建**本地任务**，选择能看到“开始使用”说明的 `EndNote-Start` 文件夹。两个技能已放在 `.bohrium/skills/` 下。
3. 在新对话中选择 `endnote-cwyw`，发送“请运行内置演示，给我看确认单”。如果技能没有显示，请按“开始使用”里的提示检查当前客户端的项目技能目录。桌面端自动发现仍待实测。

看到“上传云端”或“每次仅支持上传一个 Skill”时，请返回本地任务。工作区 ZIP 应当解压后打开，保密文稿和文献库请留在本机。

### 加到已有项目

- **能直接放入文件夹**　下载[通用双技能 ZIP](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/endnote-cwyw-skills-0.13.1.zip)。解压后把两个目录一起复制到助手实际读取的技能目录。
- **本地安装器一次只接收一个技能**　分别下载 [endnote-cwyw.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/endnote-cwyw.zip) 和 [cite-from-pdfs.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/cite-from-pdfs.zip)。两份都要安装，选择同一项目或同一用户范围。不要只复制 `SKILL.md`。

### 安装玻尔本地插件

下载 [dsh-plugin-endnote-cwyw-0.13.1.tgz](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/dsh-plugin-endnote-cwyw-0.13.1.tgz)，**无需解压**。在桌面端选择「智能体广场」→「插件」→「添加插件」→「安装本地插件」，选择这个 TGZ 文件，在「我的插件」中启用它。

使用 DSH 命令行时，可在下载目录运行对应命令。也可以在仓库根目录用 `npm pack` 自行打包。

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
