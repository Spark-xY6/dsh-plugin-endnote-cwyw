---
name: endnote-cwyw
description: Review mixed Word citations and compare drafts, check EndNote library identity, maintain a permanent library, import title/DOI/PMID lists without PDFs, build reusable full-text cards, protect cited IDs during deduplication, and insert or refresh genuine CWYW fields on macOS and Windows. Includes optional qualify checks and persistent local search.
---

# EndNote CWYW

**v0.13.1 · Zero-setup Quickstart (macOS & Windows)** — Read the [Mac workflow](references/macos-cwyw-workflow.md) before Mac desktop work, or [first-use guide](references/first-use.md) when onboarding a first-time user without asking them to hunt for `.enl` paths or install dependencies first.

Create real, refreshable EndNote fields through the official Word add-in. Treat visible citation text as insufficient evidence: a genuine result must contain EndNote field codes and embedded record metadata.

Keep attachment presence, first-page access and paper identity separate. Read the per-file checks. In a minimal installation, explain that the PDF could not be opened for validation. Ask about ambiguous numbers such as “published data[3]” before any conversion.

## Quickstart: 30-second demo & auto-routed triage (`scripts/quickstart.py`)

When a user says **"给我演示 30 秒体检"** or wants a zero-dependency first check (pure Python stdlib, no `lxml`/`pymupdf`/Word/EndNote required), run `scripts/quickstart.py` to generate an offline `report.html` (+ `report.md` / `report.json`) confirmation card outside the repository and outside `.Data`:

- **30-second synthetic trial (`--demo`)**: Run `python -B -X utf8 scripts/quickstart.py --demo --out-dir <new-out-dir>` to test collaborator draft triage (`[99]`, `{Pending, 2025 #2}`, `#60` missing PDF, APA → Nature comparison) on an isolated sandbox without touching user files.
- **Auto-routed user triage (`--docx`)**: Run `python -B -X utf8 scripts/quickstart.py --docx draft.docx [--base earlier.docx] [--enl MyLib.enl] --out-dir <new-out-dir>`. One command inspects live/temporary/typed citations, separates low-confidence dimensional intervals (such as `[2, 5] m/s`), compares drafts, discovers candidate `.enl` libraries in bounded folders, and checks closed library identity + internal PDFs when EndNote is not running.
- **Direct `<skill-dir>` path & self-check rule**: Resolve `scripts/quickstart.py` and `scripts/audit_cwyw_docx.py` directly from `<skill-dir>` (the folder containing this `SKILL.md`, e.g., `skills/endnote-cwyw` in a plugin checkout or the active `/endnote-cwyw` skill directory)—never scan whole drives or unrelated directories to locate plugin scripts. For Windows native automation readiness (including `win32gui`/`win32file`/`win32api`), run `../cite-from-pdfs/scripts/doctor.py`.
- **One-window rule**: Never leave the user juggling both Word and EndNote unnecessarily. Checking Word alone never requires closing EndNote; if `--enl` is supplied while EndNote is open, `quickstart.py` safely defers database reads (`DEFERRED_ENDNOTE_OPEN`) and asks the user to save and close EndNote before re-running.

## Start with the files the author has

- **Word only, or two drafts** — Run `scripts/audit_cwyw_docx.py --docx draft.docx --review-only` before any edits. Add `--base earlier.docx` to compare embedded groups and displays. No library or desktop session is needed. Report each occurrence separately, including repeated citations and unpaired groups. Explain why an entry could not be paired. Never infer a paper or a library ID from a visible number.
- **Word and a library** — Use `scripts/audit_handoff.py` on the closed pair. Read `document_audit.verification.citation_review` together with the identity checks. A matching paper may still need evidence for the sentence. A wrong binding is a failure even if the displayed numbers look right.
- **A missing paper** — Confirm the source, statement and insertion point. Use the adjacent cite-from-pdfs skill for PDF evidence or verified library metadata for a known paper. Format a new candidate with the official add-in and check it again against the source.

Lead with counts of live fields, temporary markers and suspected plain numbers, and note any separate `low_confidence_candidates` (dimensional unit intervals such as `[2, 5] m/s`). Quote only the minimum local context needed to find each issue. Ask which paper a marker means or whether it is ordinary text. Keep the source untouched and do not silently convert, renumber or suppress ambiguous markers. See [review interpretation](references/citation-review.md) for scope, exits and examples. Never describe a static pass as a verified whole manuscript.

## Start here on every return to a library

When the user does not know the library location or how to open it, start with [first use and library discovery](references/first-use.md). Do the lookup before asking for technical paths: reuse an existing project registration, otherwise search bounded relevant folders and present recognizable choices. Explain that `.enl` is the file to open and `.Data` is its companion folder. Persist a verified choice once; missing registered paths, duplicate-looking copies and incomplete searches never authorize selecting a replacement master. Give only the current short manual step and resume the independent work.

Find the existing project configuration before creating any work directory or index. On this workstation, consult `references/local-projects.md` if present; this private routing file is intentionally absent from the public plugin. Otherwise use the project's `endnote-project/1` JSON. Keep one canonical `.enl + .Data`, one fixed `index_dir`, and the explicit protected manuscript list. Dated candidates are snapshots, not new masters.

Read [persistent library maintenance](references/persistent-library.md) for the executable sync → search → protected-ID check → candidate update → dedup check → record receipt → publish/sync loop. A library-update task includes deduplication review every time; do not silently reset the index or forget earlier protected documents. Safe verified duplicates go to recoverable Trash through EndNote after preserving metadata, attachment links and group unions. If documents actually cite one duplicate, keep it; if none cite it, keep the greatest numeric ID. Several cited versions remain protected until a deliberate Word migration is completed.

Resolve review items from primary evidence. Persist confirmed distinct publications with `record-review` so unchanged same-title papers and original/erratum pairs are not repeatedly re-audited. Record changes invalidate that decision. Missing attachments or filename-only internal notes remain unresolved until their actual contents can be compared; a same-named external file is insufficient proof.

For finding papers and adding citations, read [full-text knowledge cards](references/knowledge-cards.md). Search the permanent index first. Use author/year filters and `--match all` or `--match phrase` when the user needs a focused result; the default remains `any`. Inspect returned physical-page excerpts in context. With readable full text, index and read the complete paper, including later pages and figures/tables; never substitute an abstract or the first 30 search pages for a full-text card. Only absence of available full text permits a clearly marked title/abstract card. Unreadable/scanned/incomplete sources stay pending. Store what the paper supports, its limits and exact physical PDF pages for future agents. Retrieval rank is not evidence that a paper supports a claim.

On first use in a project, explain that hand-edited Word citation/bibliography output is overwritten by EndNote refresh, then ask once: “修订中默认保留 EndNote 输出，终稿再按 qualify 规范优化；现在需要只检查规范，还是已到终稿、需要优化？” Continue independent citation work while awaiting an answer. Default to `draft / defer_to_final`; silence is not consent. Persist an actual answer via `format-policy`, and reuse it on later tasks. The current user's explicit choice to defer already authorizes that default. [Qualify rules and overwrite behavior](references/qualify-citations.md) distinguishes persistent library/style changes from final display edits. Do not apply this institutional profile to unrelated users or journal submissions without their selection.

Prefer the existing deterministic interfaces described in [interface map](references/interface-map.md). Computer use remains a fallback for an unsupported native action or an inspected dialog; no blind repeated clicks.

For multiple native tasks or agents, use [persistent native jobs](references/native-jobs.md): reuse one local queue, submit the explicit candidate library, and inspect saved progress by job ID. Native imports and formatting share a per-user macOS file lock or Windows mutex and durable interruption receipt. Timeout means inspect the existing attempt, not submit it again. The optional MCP stdio server is an explicit client integration, not a global configuration change.

If the model lacks reliable computer-use or a native step needs user interaction, use [manual handoff and resumption](references/manual-handoff.md). Complete the independent work and prepare the exact candidate first. Give short steps with real absolute file paths, the required visible end state, whether to leave the window open or save/close it, and what you will check on return. Explicitly explain the capability limit; do not abandon the remaining work or ask the user to repeat completed steps. The current formatter requires EndNote closed before relaunch. For a manual Word refresh, keep the matching candidate library open through refresh and save, then audit both citation identity and saved library-record associations; normal-looking numbers alone do not prove success. Manual output must not impersonate an automatic success receipt.

## Non-negotiable rules

- Preserve the named source and backup. Freeze their SHA-256 hashes and work on a separately named candidate.
- Never synthesize `EN.CITE`, `EN.CITE.DATA`, `EN.REFLIST`, `EN.Layout`, or Traveling Library XML as the primary insertion method.
- Use EndNote-recognized temporary citations such as `{Example, 2024 #1}` or `{Example, 2024 #1; Sample, 2025 #2}`, then invoke EndNote's official `ENFormatBibliography` macro. These example numbers are illustrative.
- Read a frozen copy of `<library>.Data\sdb\sdb.eni` for record and group evidence. The `.enl` file is not the readable record database.
- Never terminate existing Word or EndNote processes without explicit user approval. In particular, treat invisible `/Automation -Embedding` Word processes as potentially holding unsaved state.
- Supply the explicit candidate `--enl` for native formatting. If another library window or an unexpected dialog appears during the operation, stop and inspect the private run result before retrying on a fresh copy.
- Do not claim visual or pagination QA unless the final DOCX was actually rendered or opened and inspected.

Before live automation or recovery, follow the [macOS](references/macos-cwyw-workflow.md) or [Windows](references/windows-cwyw-workflow.md) workflow for the current host.

## Choose the route

- **Audit an existing DOCX:** run `scripts/audit_cwyw_docx.py`. Supply a frozen `--database` to verify target-library identity and `--base` to check media preservation. Without these inputs the corresponding results are `UNVERIFIED`, not implied by structural PASS.
- **Check a Word/library handoff or permanent-master project:** use `scripts/audit_handoff.py` and [handoff and master-library workflow](references/handoff-and-master-library.md). This is read-only; it does not publish over a master or deduplicate its records.
- **Convert static citations:** map every reference to a verified EndNote record, replace each static citation with an unformatted EndNote citation, remove the obsolete static bibliography only when performing a complete conversion, then format the isolated candidate.
- **Add citations to a genuine CWYW DOCX:** use [cite-from-pdfs](../cite-from-pdfs/SKILL.md) for PDF-backed additions and an updated library copy. Preserve existing fields when their embedded identities and record numbers resolve to that library. For a foreign library or duplicate record numbers for one work, `scripts/rebind_cwyw.py` checks embedded records and prepares verified temporary citations for native reformatting. Disclose any unsupported layouts or display overrides.
- **Refresh changed EndNote metadata:** correct the records in EndNote, use the official update command, and verify that the refreshed Traveling Library contains the new values. If EndNote retains stale embedded metadata, rebuild the affected citations through the temporary-citation route.
- **A Word citation no longer exists in the library:** run the persistent registry's `diagnose` first. Check library identity, Trash, published dedup mappings, backups and embedded Traveling Library records. A matching title alone does not prove deletion by deduplication. `prepare-repair` only converts verified published mappings into temporary citations on a separate copy; follow with official native formatting and independent audits. Update the Word citation itself, not only its displayed number or bibliography.
- **Repair display-only output after COM is blocked:** preserve the genuine fields and make only an explicitly bounded OOXML display/style correction. Label this as a fallback; it does not synchronize library metadata.

## Workflow

The command blocks below show Windows syntax. See the [Mac workflow](references/macos-cwyw-workflow.md) for zsh and the same evidence checks.

For an explicit request to add a list of papers, use [batch bibliographic import](references/batch-bibliography.md) first. Resolve titles/DOIs/PMIDs or supplied `.nbib` records into provenance-preserving metadata, export native NBIB where available and common RIS/ENW, and import only missing works on a candidate library. Full-text permission is not a prerequisite for metadata import. Never treat a request to find, read or discuss papers as permission to add them all. Never claim the papers have been read just because their metadata was imported.

### 1. Freeze and inspect

Record the source, backup, EndNote `.enl`, and copied `sdb.eni` paths, sizes, modification times, and SHA-256 hashes. Verify bibliographic identity and target library ID before accepting a record number. Inspect the current document before deciding whether it is static, mixed, or genuine CWYW:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\audit_cwyw_docx.py `
  --docx <source.docx> --report <audit-before.json>
```

If the document already has genuine fields, never flatten them to text.

### 2. Freeze and query the EndNote database

Close EndNote cleanly before copying the database. Copy `<library>.Data\sdb\sdb.eni` into the work directory, hash it, and query only that snapshot:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\inspect_endnote_snapshot.py `
  --database <copied-sdb.eni> --group "Example group" `
  --record-ids 1,2 --report <endnote-snapshot.json>
```

Require exact title/author/year evidence for each record. Record numbers are library-specific and must never be reused from an older snapshot without revalidation.

### 3. Prepare unformatted citations

Insert plain temporary citations in this exact family of forms:

```text
{Author, 2024 #123}
{Author, 2024 #123; Other, 2021 #456}
```

Within the verified target library, the record number selects the mapped record. It is not a cross-library identity. Keep the author and year aligned with the verified record so a human can audit the placeholder. Count citation groups and unique record IDs before invoking Word.

### 4. Format through the installed CWYW add-in

Save and close EndNote normally, then pass the exact candidate library. The formatter opens and verifies that target before interacting with Word:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\format_cwyw.py `
  --enl <candidate-library.enl> `
  --input <pre-cwyw.docx> --output <cwyw-candidate.docx> `
  --style "Nature" --expect-main <citation-group-count> `
  --expect-references <unique-reference-count> `
  --expect-record-ids 123,456 --require-superscript `
  --report <format-report.json>
```

Use `--preflight-only` to check paths, placeholders and expected counts before live formatting. It does not establish desktop readiness or verify a running Office session. Inspect processes and windows separately when their state is uncertain. The formatter refuses to overwrite outputs. It uses Word's `ENFormatBibliography`; when possible, it changes only the style element of an existing native layout before the first macro. The inspected Configure Bibliography dialog remains fallback. See `native-jobs.md` for tested versions and failure boundaries.

### 5. Prove the result independently

Audit the saved package without relying on the automation report:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\audit_cwyw_docx.py `
  --docx <cwyw-candidate.docx> --base <frozen-source.docx> `
  --database <frozen-candidate-sdb.eni> `
  --expect-main <citation-group-count> --expect-references <unique-reference-count> `
  --expect-record-ids 123,456 --expect-style "Nature" `
  --require-superscript --report <audit-after.json>
```

Treat `EN.CITE.DATA` as an implementation detail: grouped citations use it, single-record citations may not. Do not require its count to equal the main citation count.

The snapshot must be outside the live `.Data/sdb` directory. Freeze it after EndNote closes, record its hash, and keep it unchanged during checking. The auditor parses embedded metadata, verifies active target records and library IDs, and compares bibliographic identity. A record number alone is insufficient.

With `--base`, any added, missing or changed media fail media preservation. To enforce the non-media package boundary, repeat `--allow-changed-member <exact-member>` for each member allowed by the edit manifest. If no list is supplied, package-change scope remains `UNVERIFIED`. Allowing `word/document.xml` does not prove that its non-target text or formatting is unchanged; check those separately for a constrained edit.

### 6. Release through explicit gates

Require all of the following before replacing any named target:

- ZIP CRC and XML parsing pass; internal relationships resolve.
- Expected main `EN.CITE` count, exactly one `EN.REFLIST`, and zero temporary citations remain.
- Every main citation contains parseable bibliographic metadata in its field code or `w:fldData`; empty record tags do not pass.
- Field-derived record IDs and `EN.Libraries` record IDs match the expected set, and the frozen target-library identity check passes.
- The requested output style is present in `EN.Layout`; superscript checks pass when required. Also inspect actual citation and bibliography output: a matching style name alone can coexist with stale numeric citations. Script PASS does not replace this display check.
- Source and protected backup hashes remain frozen.
- Package/media differences are within the declared edit boundary. If Word rewrites media, rebuild from the frozen base using only the explicitly required OOXML members and re-audit.
- The final candidate hash equals the delivered target hash.

Read the report's `verification` entries, not only its legacy top-level `status`. Static `status_scope` is `requested_static_checks_only`. Structure, reference identity, media preservation, package-change scope, native formatting, reopening, deletion/refresh/reinsertion and visual QA are separate evidence. Unexecuted native stages stay `UNVERIFIED`; a recovered or reopened DOCX does not prove another refresh will succeed. Bind acceptance receipts to the exact tested code/package hash, input hashes, date and Word/EndNote versions. Keep historical test results under their original version.

## Failure policy

On macOS follow [Mac queue and recovery](references/macos-cwyw-workflow.md#queue-and-recovery). The process and COM recovery rules below apply to Windows.

- If Word waits for a library or another window appears, stop the attempt and inspect its result. Resolve the interfering window and retry on a fresh candidate. Close only verified attempt-owned documents normally; do not force-terminate pre-existing Office processes.
- If Configure Bibliography returns before the bibliography changes, run the official update again and wait for stable counts/style instead of saving immediately.
- If COM returns an RPC/re-entrancy error, first inspect or recover the exact running document. A failed call can still leave a fully formatted in-memory document.
- The formatter pauses after a failed native macro; it does not automatically retry the macro or save an AutoRecover result as success. Failed close or an owned Word process that has not exited blocks publication. Verify the original process handle, creation time and zero exit code. The timeout stops subsequent work but cannot cancel an already submitted COM call; launch, cleanup and some Office calls do not have a hard wall-clock deadline. Preserve the failed receipt and inspect the owned window before a separately chosen recovery. For crash/AutoRecover recovery, prove the recovered file belongs to the exact attempt before native save-as, then audit and reopen it. Report another refresh as unverified unless actually performed; do not automatically repair global Office/VBA components.
- If hidden Word instances block initialization, report their exact process state and request approval before terminating only the verified automation instances.
- If a custom style is absent from the CWYW selector, use an available official style for field creation, then fix style registration. Do not confuse successful field creation with successful style selection.

## Additive cross-machine options

- **Windows library launch (`--enl`):** required for native formatting; pass a closed exact candidate library. `format_cwyw.py` refuses to reuse an already-running EndNote with unverified library identity, opens the explicit path, checks the library title for the launched PID, and closes only that instance. It verifies/connects `EndNote.WordAddin.Connect` and retries transient `RPC_E_CALL_REJECTED` errors.
- Windows examples use conda `base`. Use an already configured, verified Windows interpreter; do not install globally or change environment settings as part of a citation task. If `conda run` itself cannot start, verify the base interpreter's executable and prefix before invoking that interpreter directly. Keep both skill folders together so sibling imports resolve. The repository's `requirements.txt` describes dependencies when installation is separately needed and authorized.
- **Active-record filtering (`trash_state`):** `scripts/inspect_endnote_snapshot.py` excludes trashed EndNote records (`trash_state != 0`) by default and exposes normalized `doi`, `abstract`, and `url` fields when present. Pass `--include-trashed` to include Trash records or `--all-records` to dump all active records.
- **Track Changes and notes:** `scripts/audit_cwyw_docx.py` excludes deleted text (`w:delText`) from visible temporary-citation checks and ignores optional bibliography headings. Footnotes/endnotes are scanned for temporary citations; their complete CWYW field topology and identity remain outside this check.
- **Media restoration:** `--restore-media-out <repaired.docx>` with `--base` can restore rewritten media where the supported member layout matches. Keep the raw native output and before/after audits. Missing or added media require investigation, and byte restoration alone does not establish visual correctness.


