# Reading a mixed Word draft

> **Quickstart shortcut (v0.13.0):** If you only want an instant one-page Chinese HTML triage card (`.html` + `.md` + `.json`) with zero dependencies, library discovery, and copyable reply buttons, run `<skill-dir>/scripts/quickstart.py --demo --out-dir <new-dir>` or `--docx draft.docx --out-dir <new-dir>`.

Use Python 3.10+ with both skill folders installed. Resolve `<skill-dir>` directly from `endnote-cwyw` (`SKILL.md`'s parent folder) instead of scanning drives for plugin files. A review reads DOCX packages locally and starts no desktop applications.

```powershell
conda run -n base python -B -X utf8 <skill-dir>\scripts\audit_cwyw_docx.py --docx draft.docx --review-only --report inventory.json
conda run -n base python -B -X utf8 <skill-dir>\scripts\audit_cwyw_docx.py --docx draft.docx --base earlier.docx --review-only
```

Use a new report path. Keep reports local. They can contain text fragments, paths, embedded titles and library identifiers. Share a minimal invented example when reporting a problem.

## What the author should see

For example, a Word draft may have two editable fields and a separate sentence ending in `[99]`. Report the paragraph and nearby words, and ask the author to confirm the source or mark this as ordinary text. The number alone establishes neither a missing reference nor the identity of a paper. Never use 99 as an EndNote record number. A temporary marker such as `{Example, 2024 #17}` needs a confirmed library and a refresh on a copy.

1. Read `live` in field order. Each field has its own display, location and embedded records. Check `metadata_valid` before using these records. Use a frozen target snapshot for independent identity verification.
2. Review `candidates` and `temporary` separately, and check `low_confidence_candidates` as a separate low-priority bucket for unit-bearing intervals. Paragraphs are one-based XML paragraph positions in the main body, including tables and possible intervening text boxes. Table, row and cell are one-based physical positions. They can differ from Word's visual numbering. A tracked insertion is flagged. Context gaps are shown with an ellipsis.
3. With a base, `comparison.pairs` links unique groups by exact ordered library IDs, record numbers, titles, first author family names, years, DOIs and accession numbers. Read the previous display and new display together. `unpaired` keeps repeated, changed and missing groups for inspection and triggers `REVIEW`. An unreadable comparison is `UNVERIFIED`. The separate `marker_status` describes the current draft alone. Check both lists of external markers (`previous_low_confidence` records prior-draft dimensional intervals). No positional or cross-library match is guessed.
4. For final delivery, use the [closed library check](handoff-and-master-library.md). Resolve each candidate with the author, verify any changes on a copy and report the separate identity, native refresh, reopen and evidence results.

## Scope and automation

Tight prose such as “published data[3]” stays in the review list with an ambiguity flag. Check the sentence and numbered bibliography before connecting it to a paper. Explicit programming contexts such as an array access, assignment or chained index remain filtered.

The review recognizes numeric square brackets including full-width forms and halfwidth/fullwidth tilde ranges (`[22~25]`, `[22～25]`), some superscripts including inherited Word styles, and common temporary markers. It skips field results, deleted material and consecutive bracket-numbered rows following a recognized bibliography heading. It filters common array expressions, powers and statistical intervals (`95% CI [1, 2]`), and routes bracketed multi-number intervals followed by physical units (such as `[2, 5] m/s`, `[15~25] °C`) into `low_confidence_candidates` (preserving human confirmation without auto-deleting, while explicit citation cues such as `文献[2, 5] m/s` stay in `candidates`). These heuristics can miss citations or flag ordinary numbers. Check unusual styles, equations, text boxes, notes, headers, footers, author-date text and custom reference sections separately. Notes are checked only for temporary markers. No change-tracking decisions are applied.

| Entry | Result | How to consume it |
| --- | --- | --- |
| `--review-only` | `NO_CANDIDATES` (0), `REVIEW` (2), `UNVERIFIED` (1) | Inventory only. No requirement for live fields, bibliographic identity, evidence or style. Also check the separate comparison status when a base is supplied. |
| Full audit CLI | `PASS` (0), `REVIEW` (2), `FAIL` (1) | Read `static_status`, `checks` and `verification.citation_review`. A required check failure takes precedence over review. Argument errors can also exit 2 without a report. |
| Python `audit()` | `decision` for delivery, `status` for requested static checks | Existing native formatting callers can retain a valid candidate while an author reviews uncertain numbers. |
| Handoff | `PASS`, `REVIEW` or `FAIL` | Read JSON status and warnings. The existing handoff CLI can exit successfully with warnings. |

An invalid ZIP, unreadable file or other execution error can stop the command before it emits JSON. Treat a missing report as unverified. No review result authorizes writing a library or a manuscript.
