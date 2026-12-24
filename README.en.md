# EndNote Library & Editable Word Citation Assistant (`dsh-plugin-endnote-cwyw`)

[简体中文](README.md) · [Download](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/latest) · [Changelog](docs/CHANGELOG.md) · [Evaluation](docs/evaluation.md)

Organize new papers in an existing **EndNote library**, locate passages in the original PDFs and add editable citations to a **Word** copy using the official Cite While You Write add-in. When a coauthor uses a different library, reconnect citations by publication identity. Check any flagged attachment, ambiguous number or changed claim before continuing.

## What It Covers

- **Long-term library maintenance & exact lookup**: Finds forgotten `.enl` libraries in bounded folders, deduplicates and imports PDFs or DOI / PMID / title lists on copies, protects cited record IDs, and links full-text cards back to exact physical PDF pages.
- **Page-verified live Word citations**: Previews target sentences, physical PDF pages, and verbatim excerpts before writing refreshable EndNote fields via CWYW; converts static citation numbers and supports Nature, APA 7th, Annotated, and style switching on copies across Windows and macOS.
- **Cross-library handoff & mixed-citation triage**: Rebinds collaborator manuscripts by DOI/PMID/title identity (never trusting matching record numbers across libraries), separates live CWYW fields from `{temporary}` markers, plain typed numbers like `[99]` (including `[22~25]` / `[22～25]` tilde ranges), and missing internal PDFs while filtering common false positives (`95% CI [1, 2]`, `values[3]`) and listing unit-bearing intervals (such as `[2, 5] m/s`) separately as low-confidence confirmations without auto-deleting.
- **Zero-setup 30s onboarding & copy-only safety**: Runs a 30-second synthetic trial and read-only `.docx` triage on **Python 3.10+ stdlib alone** (zero third-party packages or Office needed), producing an offline interactive HTML confirmation card (`report.html`) with one-click reply templates and SHA-256 `inputs_unchanged` verification. Native operations queue safely and fall back cleanly to [manual handoff](skills/endnote-cwyw/references/manual-handoff.md) when UI control is unavailable.

## Ask your local AI assistant to install both skills

If your assistant can access GitHub and install local skills, paste this request into your chat.

```text
Install skills/endnote-cwyw and skills/cite-from-pdfs together from https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw at tag v0.13.1 in your user skills directory. Check both destinations first and stop if either already exists. Then run only the built-in demo and show me the report.
```

Start a new conversation and look for `endnote-cwyw` to review Word citations and manage your library, and `cite-from-pdfs` to add references from PDF evidence. **Keep both folders side by side.** They share scripts. The demo uses synthetic files and requires only Python 3.10 or newer.

## Other ways to install

Choose one route. If you already use the plugin, you can keep using it.

### Open a ready-made local workspace in Bohrium

1. Download [EndNote-Start.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/EndNote-Start.zip) and extract it to a new location.
2. Create a **local task** in the Bohrium desktop app. Select the `EndNote-Start` folder containing the getting-started files (`开始使用`). Both skills are under `.bohrium/skills/`.
3. In a new chat, choose `endnote-cwyw` and ask it to run the built-in demo. If the skills are missing, check the project's skill directory for your client. Automatic discovery in the desktop app still needs verification.

If the dialog asks you to upload a single skill to the cloud, return to the local task and open the extracted workspace. Keep private manuscripts and libraries on your machine.

### Add both skills to an existing project

- **Manual setup** — Extract the [portable pair](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/endnote-cwyw-skills-0.13.1.zip) and copy both folders to the skills directory your assistant reads.
- **Local installers that accept one skill at a time** — Download [endnote-cwyw.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/endnote-cwyw.zip) and [cite-from-pdfs.zip](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/cite-from-pdfs.zip). Install both into the same project or user scope. Keep the full folders, including the scripts.

### Install the local Bohrium plugin

Download [dsh-plugin-endnote-cwyw-0.13.1.tgz](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/download/v0.13.1/dsh-plugin-endnote-cwyw-0.13.1.tgz) and **leave it compressed**. In the desktop app, open Agent Plaza → Plugins → Add plugin → Install local plugin. Choose the TGZ and enable it in My plugins.

For the DSH CLI, run the appropriate command from the download directory. You can also build the plugin with `npm pack` at the repository root.

```zsh
# macOS
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.13.1.tgz"
```

```powershell
# Windows
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.13.1.tgz').Path
```

**Prompts you can send right away:**

| Goal | Prompt |
| --- | --- |
| 30s zero-setup demo | “Use endnote-cwyw to run the built-in 30s `--demo` triage sandbox and open the one-page confirmation card.” |
| Add PDF-backed CWYW citations | “Use cite-from-pdfs to preview additions for `Manuscript.docx` with PDFs in `Papers` and `MyLib.enl`, then update copies.” |
| Collaborator handoff & triage | “Keep my files untouched: use endnote-cwyw to audit `Handoff.docx` against `MyLib.enl` (or find `.enl` nearby), flagging typed numbers and missing PDFs.” |
| Batch bibliographic import | “Add these DOIs / PMIDs / titles into the project library via deduplicated NBIB/RIS first, then attach available PDFs.” |
| Resume existing project library | “Read the existing index, full-text cards, and protected documents first, then sync only what changed.” |

Or run post-install self-checks and mixed-draft triage directly from the repo root (or resolved `<skill-dir>`, without scanning drives; Windows / macOS, zero Word/EndNote needed for static checks):

```powershell
# 1. DSH plugin check (if installed via DSH) & chat invocation names: /endnote-cwyw or /cite-from-pdfs
dsh plugin --profile web list

# 2. Zero-dependency 30s demo (writes offline report.html)
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --demo --out-dir ../endnote-demo-out

# 3. Direct mixed-draft check (offline HTML confirmation card or JSON review inventory)
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --docx draft.docx --out-dir ../endnote-triage-out
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/audit_cwyw_docx.py --docx draft.docx --review-only --report ../review.json

# 4. Windows/macOS native Word + EndNote + pywin32 (win32gui / win32file / win32api) readiness check
conda run -n base python -B -X utf8 skills/cite-from-pdfs/scripts/doctor.py
```

**Requirements & the One-Window Rule:**
- **Demo, mixed-citation triage, draft diffing, & library discovery**: **Python 3.10+ stdlib only** — no Office apps or extra packages required.
- **Native import & Word CWYW formatting**: Microsoft Word, EndNote Desktop (with official CWYW add-in), and [requirements.txt](requirements.txt) (plus `pywin32` on Windows). Save and close EndNote normally before native script runs; read-only triage automatically defers database reads (`DEFERRED_ENDNOTE_OPEN`) if EndNote is open.

## Guides & Scope

- **References**: [First-Use Guide](skills/endnote-cwyw/references/first-use.md) · [PDF Citations & Troubleshooting](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [macOS Guide](skills/endnote-cwyw/references/macos-cwyw-workflow.md) · [Handoff & Master Library](skills/endnote-cwyw/references/handoff-and-master-library.md) · [Mixed Citation Scope](skills/endnote-cwyw/references/citation-review.md) · [Manual Handoff](skills/endnote-cwyw/references/manual-handoff.md) · [Changelog](docs/CHANGELOG.md) · [Related Tools](docs/landscape.md) · [MIT License](LICENSE)
- **Scope**. On a Windows sample, v0.13.0 created editable fields in Word 16 with EndNote 21, reopened and refreshed the document, then removed and reinserted a citation. Both citation and bibliography counts went from 2 to 1 and back to 2. The displayed citations also changed from Nature to APA 7th and back. The most recent macOS desktop sample used v0.10.0. Static triage covers the main body and ordinary tables. Notes, text boxes, equations, plain author-date text and support for scientific claims still require human review.
