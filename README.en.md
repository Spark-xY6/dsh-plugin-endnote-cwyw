# EndNote Library & Editable Word Citation Assistant (`dsh-plugin-endnote-cwyw`)

[简体中文](README.md) · [Download v0.12.0](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.12.0) · [Changelog](docs/CHANGELOG.md) · [Evaluation](docs/evaluation.md)

A cross-platform **Windows & macOS** assistant covering the full academic citation lifecycle: **long-term EndNote library maintenance, PDF page-verified CWYW insertion, collaborator cross-library rebinding, and mixed-citation screening**. Every change happens on isolated copies using the official EndNote Cite While You Write (CWYW) add-in so collaborators keep truly editable citations while source documents, libraries, and PDFs stay untouched.

## What It Covers

- **Long-term library maintenance & exact lookup**: Finds forgotten `.enl` libraries in bounded folders, deduplicates and imports PDFs or DOI / PMID / title lists on copies, protects cited record IDs, and links full-text cards back to exact physical PDF pages.
- **Page-verified live Word citations**: Previews target sentences, physical PDF pages, and verbatim excerpts before writing refreshable EndNote fields via CWYW; converts static citation numbers and supports Nature, APA 7th, Annotated, and style switching on copies across Windows and macOS.
- **Cross-library handoff & mixed-citation triage**: Rebinds collaborator manuscripts by DOI/PMID/title identity (never trusting matching record numbers across libraries), separates live CWYW fields from `{temporary}` markers, plain typed numbers like `[99]`, and missing internal PDFs while filtering common false positives (`95% CI [1, 2]`, `values[3]`).
- **Zero-setup 30s onboarding & copy-only safety**: Runs a 30-second synthetic trial and read-only `.docx` triage on **Python 3.10+ stdlib alone** (zero third-party packages or Office needed), producing an offline interactive HTML confirmation card (`report.html`) with one-click reply templates and SHA-256 `inputs_unchanged` verification. Native operations queue safely and fall back cleanly to [manual handoff](skills/endnote-cwyw/references/manual-handoff.md) when UI control is unavailable.

## Install in 3 Steps & Try in 30 Seconds

**Option 1 — Standalone Skills Archive (Recommended: Bohrium / Codex / Claude Code / Agent CLIs)**
1. Download `endnote-cwyw-skills-0.12.0.zip` from [GitHub Release v0.12.0](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.12.0).
2. Unzip it to get `endnote-cwyw/` and `cite-from-pdfs/` (each containing `SKILL.md`).
3. Copy both folders into your agent skill directory (e.g., `.bohrium/skills/`, `.dsh/skills/`, or `~/.agents/skills/`), then invoke `/endnote-cwyw` or `/cite-from-pdfs`.

**Option 2 — DSH Plugin Bundle**
Download `dsh-plugin-endnote-cwyw-0.12.0.tgz` from the same release (or run `npm pack` at repo root):

```zsh
# macOS
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.12.0.tgz"
```

```powershell
# Windows
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.12.0.tgz').Path
```

**Prompts you can send right away:**

| Goal | Prompt |
| --- | --- |
| 30s zero-setup demo | “Use endnote-cwyw to run the built-in 30s `--demo` triage sandbox and open the one-page confirmation card.” |
| Add PDF-backed CWYW citations | “Use cite-from-pdfs to preview additions for `Manuscript.docx` with PDFs in `Papers` and `MyLib.enl`, then update copies.” |
| Collaborator handoff & triage | “Keep my files untouched: use endnote-cwyw to audit `Handoff.docx` against `MyLib.enl` (or find `.enl` nearby), flagging typed numbers and missing PDFs.” |
| Batch bibliographic import | “Add these DOIs / PMIDs / titles into the project library via deduplicated NBIB/RIS first, then attach available PDFs.” |
| Resume existing project library | “Read the existing index, full-text cards, and protected documents first, then sync only what changed.” |

Or run the zero-dependency 30-second demo directly from repo root:

```powershell
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --demo --out-dir ../endnote-demo-out
```

**Requirements & the One-Window Rule:**
- **Demo, mixed-citation triage, draft diffing, & library discovery**: **Python 3.10+ stdlib only** — no Office apps or extra packages required.
- **Native import & Word CWYW formatting**: Microsoft Word, EndNote Desktop (with official CWYW add-in), and [requirements.txt](requirements.txt) (plus `pywin32` on Windows). Save and close EndNote normally before native script runs; read-only triage automatically defers database reads (`DEFERRED_ENDNOTE_OPEN`) if EndNote is open.

## Preview

![Actual read-only Word reopen preview with verified editable CWYW citations](docs/images/native-v090.png)

> Isolated copy formatted via official EndNote CWYW and verified after a fresh read-only Word reopen. Additional versioned desktop captures live in [Evaluation](docs/evaluation.md).

## Guides & Scope

- **References**: [First-Use Guide](skills/endnote-cwyw/references/first-use.md) · [PDF Citations & Troubleshooting](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [macOS Guide](skills/endnote-cwyw/references/macos-cwyw-workflow.md) · [Handoff & Master Library](skills/endnote-cwyw/references/handoff-and-master-library.md) · [Mixed Citation Scope](skills/endnote-cwyw/references/citation-review.md) · [Manual Handoff](skills/endnote-cwyw/references/manual-handoff.md) · [Changelog](docs/CHANGELOG.md) · [Related Tools](docs/landscape.md) · [MIT License](LICENSE)
- **Scope**: Static triage (`PASS`/`REVIEW`) covers requested XML body/table checks without launching Word; footnotes/endnotes (aside from temporary markers), text boxes, equations, plain author-date text, and scientific claim validity require human review. Native desktop test runs retain their tested version attribution (`v0.11.0` Windows, `v0.10.0` macOS sample copies).
