# Editable EndNote citations and library handoff (`dsh-plugin-endnote-cwyw`)

[简体中文](README.md) · [Workflow](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [Versioned evidence](docs/evaluation.md)

Continue a collaborator's live-cited Word manuscript when your EndNote library uses different record numbers, or add references supported by local PDFs. The plugin checks bibliographic identity and page evidence, then produces an editable Word document and paired `.enl + .Data` on isolated copies.

Handoff checks distinguish citation identity, available attachments, independently supplied source PDFs, and Word operations actually tested. Source documents, libraries and PDFs remain unchanged.

Keep one permanent project library and reusable local index. [Maintenance](skills/endnote-cwyw/references/persistent-library.md) protects actually cited IDs, otherwise selects the largest duplicate ID, retains verified replacement history and prepares missing-citation repairs. [Knowledge cards](skills/endnote-cwyw/references/knowledge-cards.md) use complete available full text; title/abstract cards are explicitly labelled fallbacks. Persistent local FTS5 search reuses unchanged rows. The optional [qualify profile](skills/endnote-cwyw/references/qualify-citations.md) asks once and defaults to postponing display-only polishing until the final version. The [interface map](skills/endnote-cwyw/references/interface-map.md) separates verified automation from UI fallback.

## 0.12.0 lowers first-time onboarding with a 30s stdlib demo and triage card

First-time users do not need to hunt down `.enl` paths or install desktop dependencies (`lxml`/`pymupdf`/Office) before trying the plugin. Start from whatever is on hand with a single command (`skills/endnote-cwyw/scripts/quickstart.py`):

- **30-second zero-setup trial (`--demo`)**: Creates an isolated synthetic collaborator draft + mini library outside the repository and generates an offline, single-page interactive HTML confirmation card (`report.html` + `report.md` + `report.json`) showing how `[99]` typed numbers, `{Pending, 2025 #2}` temporary tags, APA → Nature display updates, and `#60` missing internal PDFs are flagged while `95% CI [1, 2]` and `values[3]` remain protected.
- **Auto-routed user triage (`--docx`)**: Pass one draft (`--docx`), two drafts (`--base earlier.docx`), or a Word + library pair (`--enl MyLib.enl`). Word-only scans automatically discover candidate `.enl` libraries within bounded folders without guessing a master; paired checks defer live database access (`DEFERRED_ENDNOTE_OPEN`) whenever EndNote Desktop is running so your session stays protected.
- **Zero-byte input safety**: Verifies SHA-256 fingerprints before and after (`inputs_unchanged`) and includes one-click reply templates in `report.html` so users confirm edge cases in plain language instead of editing XML or long paths.

```powershell
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/quickstart.py --demo --out-dir ../endnote-demo-out
```

## 0.11.0 reviews mixed citations before handoff

Two editable citations can agree with the target library while another sentence contains a typed `[99]`. The review locates the marker and shows the surrounding words. Confirm the intended paper or classify it as ordinary text. The plugin never binds a display number to a library record.

- **Word alone** — Ask for a read-only list of live fields, temporary markers and possible typed numbers. Ordinary table entries include physical cell locations.
- **Two drafts** — Add `--base earlier.docx` to compare displays for uniquely matched embedded groups. Repeated occurrences stay separate.
- **Word and a library** — Request the handoff audit. It checks the target identity and attachments and raises review warnings independently.

```powershell
conda run -n base python -B -X utf8 skills/endnote-cwyw/scripts/audit_cwyw_docx.py --docx draft.docx --review-only --report review.json
```

Keep reports local. They may contain excerpts and library identifiers. Brackets and superscripts in the body and ordinary tables are heuristic. Check notes, text boxes, equations and author-date text separately. The full audit CLI now returns `REVIEW` (exit 2) for unresolved markers when requested checks pass. See [scope and API compatibility](skills/endnote-cwyw/references/citation-review.md).

## 0.10.0 adds Word and EndNote on macOS

Both skills can now import missing journal articles into a library copy, retain internal PDF attachments and format citations through the official Cite While You Write add-in on Mac. Word saves and reopens the document, then the plugin checks the library binding, record IDs and style. The Annotated audit now distinguishes abstracts from additional references.

Read the [Mac guide](skills/endnote-cwyw/references/macos-cwyw-workflow.md) for permissions and commands. Close other documents and libraries first. Verify the library, record number and metadata if Word prompts for a match. Inspect an interrupted job before continuing. The research plugin and the vendor add-in have independent versions.

Tested with sample copies on Word 16.110.2 and EndNote 2025.4.1 for Mac, including APA 7th, Annotated, Nature, PDF-backed additions, reuse and reopen. Other versions, complex pagination and Windows desktop actions were outside this Mac session.

## 0.9.0 history

The existing persistent index now supports author names, optional `any/all/phrase` matching, author/year filters before limiting results, and verbatim locations with physical PDF pages and source hashes. Broad `any` search remains the default. Stale PDF sources and outdated authored cards are excluded from current evidence. Failed native formatting is not automatically retried or recovered as success; publishing requires verified normal shutdown of the original Word process and a saved-file audit.

This version passed **217 Python and two DSH tests**, plus a real Word 2→1→2 citation loop and final read-only reopen/PDF export. Three stages passed independent frozen-library identity and image preservation checks. Eight predefined exact retrieval tasks improved from 0/8 in 0.8.0 to 8/8; this is a narrow added-capability benchmark, not a claim that prior search was unusable. A separate community-built document displayed normal citation numbers but contained an invalid record ID; publication was blocked.

[Versioned validation and limitations](docs/native-v090-validation.md). Large-library performance, human usability, broad model comparisons and a new live native-import run were not tested. Source-parser upgrades may require source refresh and renewed card review. Already submitted COM calls cannot be forcibly cancelled by the timeout. Package validation and actual app installation are reported separately.

## 0.8.0 history: queued native import and a closed CWYW acceptance loop

The existing bibliography importer now uses `endnote_submit_import` in the same persistent MCP queue as Word formatting, with shared job states, frozen inputs and interruption recovery. Candidate acceptance cross-binds the `.Data` tree, ENW input, before/readback snapshots, live database and input-to-new-ID mapping. The shared import path also compares every existing active and Trash row. Persistent-index writes now use a real OS byte lock, tested with a second Python process.

![Actual v0.8.0 final-page preview exported after a read-only Word reopen](docs/images/native-v080-author-date.png)

On public copies under Word 16 / EndNote 21, **206 Python and two DSH tests passed**. A real MCP import survived restart from `queued` to `succeeded`, grew the active library 190→192 and added only IDs 2470/2471. Queued manifest and `.Data` mutations were rejected before Office started. The bounded fallback found the button labelled “确定” and posted exactly one click. This version also re-ran deletion → official refresh → reinsertion → read-only reopen: two citations, two references, no temporary citations, and the ordinary footer `PAGE` field rendered as `Page 1`. Both papers have all-page full-text cards; a fresh Python process reused them without updating search rows.

These results cover this environment and small sample only. Candidate import success is not master publication, and static PASS does not replace native or visual checks. The 177 tests and native results from 0.7.0 remain historical and are not inherited here. [Full v0.8.0 validation and limits](docs/native-v080-validation.md) · [Machine-readable evidence](docs/native-v080-evidence.json) · [Queue and recovery](skills/endnote-cwyw/references/native-jobs.md) · [MIT attribution](THIRD_PARTY_NOTICES.md)

## Start even when you do not know where the library is

Say: “Help maintain this manuscript's references. I do not know where my EndNote library is or how to open it.” The assistant first reuses an existing project registration, then searches bounded relevant folders if needed and offers recognizable choices. The `.enl` is the file to open; `.Data` is its companion folder. You do not need to locate the database or write a configuration yourself.

A verified permanent library is reused on return. Multiple copies require a meaningful choice, rather than a guess based on date or size. Manual steps use real paths, one stage at a time, followed by result checks. The read-only discovery helper and [first-use guide](skills/endnote-cwyw/references/first-use.md) do not choose a new master, create an empty library or move files automatically.

Version 0.6.0 passed 158 Python tests (19 new discovery cases) and two plugin-loading tests. A public sample yielded one candidate; a registered return visited zero directory entries. All eight source files remained unchanged, and real Windows junctions were skipped. No first-time-user or abandonment-rate study was performed. [Validation](docs/onboarding-validation.md) · [Evidence](docs/onboarding-evidence.json)

## Existing 0.5.0 evidence: resume the next maintenance session

![Measured persistent indexing and review findings](docs/images/maintenance-showcase.png)

A real library with 1,020 active records reused its snapshot and all three registered manuscript scans on repeated sync. Primary-source checks resolved three of five review pairs as distinct publications; two pairs remain unresolved because four linked attachments are missing. No records were proposed for deletion. Checked decisions persist and become stale when records change. This image is a screenshot of the actual run-receipt report, not a native Word screenshot.

![Measured PMID, DOI and title metadata collection](docs/images/batch-showcase.png)

Three representations of one public paper produced one canonical record with 20 ordered authors. An offline repeat used ten cache accesses and no network. Raw NBIB and Unicode-enriched RIS/ENW are retained separately. No full text was downloaded and no native import was performed. [Validation details](docs/maintenance-validation.md) · [Machine-readable results](docs/maintenance-evidence.json)

## What it does

- **Continue when the model cannot reliably control the desktop.** The [manual handoff guide](skills/endnote-cwyw/references/manual-handoff.md) requires exact candidate paths, minimal UI steps and a clear return point. Keep the matching library open through a manual Word refresh and save; close EndNote normally before restarting the current formatter. After the user returns, inspect the result before retrying. On 2026-12-06 both routes passed on isolated copies of a 191-record sample library: two genuine citations, two references and no temporary citations, with matching record associations and DOI identities. A negative control looked correct but had empty saved library-record associations when refreshed without the matching library open; opening it and refreshing a new copy restored them. The assistant performed the human steps using computer-use; this was not a human usability study. A native file-selection dialog was dismissed; no promotional popup appeared. Existing attachment caveats keep the overall static handoff at `REVIEW`. [Native evidence and screenshots](docs/manual-handoff-validation.md).

- **Add an explicitly requested reference list without needing PDFs.** [Batch metadata import](skills/endnote-cwyw/references/batch-bibliography.md) resolves titles, DOIs, PMIDs or supplied NBIB, preserves original PubMed records, exports RIS/ENW, and deduplicates before importing missing works into a separate candidate library. Cached metadata and receipts persist across sessions.

- **Reconcile citations across libraries.** The same `#60` may identify different papers. Match DOI, PMID and title/author/year metadata, then rebind verified citations through the official EndNote CWYW add-in.
- **Preview the source page.** Show each target sentence, physical PDF page, excerpt and reuse/import decision. Software verifies where the excerpt occurs; the reader must still judge whether it supports the claim.
- **Deliver an auditable Word/library pair.** New PDFs are attached to their records. Existing links, file existence and matches to independent source PDFs are separate results. Missing old attachments are reported rather than described as complete.
- **Check projects with a permanent master library.** Configure the master, protected documents and required groups, then check a candidate against them. The default does not publish over the master or perform whole-library deduplication. See [handoff and master-library workflow](skills/endnote-cwyw/references/handoff-and-master-library.md).

![Cross-library rebinding and citation editing in a historical isolated case](docs/images/collaborator-handoff-showcase.png)

The figure shows historical cases, not a fresh acceptance test for the current version. [Evaluation](docs/evaluation.md) separates evidence by version and scope.

## Audit changes

The static audit parses embedded records and rejects empty metadata. When given a frozen database snapshot, it checks library identity, active records and bibliographic identity. When given a base DOCX, added, missing or changed media affect the preservation result. Allowed package changes can be declared individually.

Reports separate structure, identity, media preservation, native formatting, reopening and deletion/refresh/reinsertion. A static `PASS` covers only the requested static checks; unexecuted Word operations remain `UNVERIFIED`. Historical desktop results retain their original version attribution.

## Use it

The 30-second trial, mixed-citation triage, draft comparison, and bounded library discovery run on **Python 3.10+ stdlib alone** with no Office or third-party package install required. Native library import and CWYW formatting require macOS or Windows, Microsoft Word, EndNote Desktop, the official CWYW add-in, and compatible Python dependencies. Download the [0.12.0 release](https://github.com/Spark-xY6/dsh-plugin-endnote-cwyw/releases/tag/v0.12.0) (both `.tgz` for DSH and `endnote-cwyw-skills-0.12.0.zip` for Codex/Claude Code skill folders) or run `npm pack` in the repository root:

**macOS (DSH bundle)**

```zsh
dsh plugin --profile web add "$PWD/dsh-plugin-endnote-cwyw-0.12.0.tgz"
```

**Windows (DSH bundle)**

```powershell
dsh plugin --profile web add (Resolve-Path '.\dsh-plugin-endnote-cwyw-0.12.0.tgz').Path
```

**Standalone skills archive**: Unzip `endnote-cwyw-skills-0.12.0.zip` and copy `endnote-cwyw` and `cite-from-pdfs` into your agent skill root (such as `~/.agents/skills/`).

Give your assistant a quickstart request (`--demo`) or your manuscript, PDF folder, and `.enl` path. Save and close EndNote normally before native library operations; read-only file checks do not launch Office.

| Goal | Prompt |
| --- | --- |
| 30s zero-setup trial | “Use endnote-cwyw to run the built-in `--demo` triage sandbox and open the one-page confirmation card.” |
| Read-only draft + find `.enl` | “Keep my source unchanged: use endnote-cwyw quickstart triage on `draft.docx` and list candidate `.enl` libraries nearby.” |
| Continue a collaborator's manuscript | “Use endnote-cwyw and cite-from-pdfs to reconcile Handoff.docx with MyLib.enl, rebind on copies, and import the confirmed papers and PDFs from Papers.” |
| Preview additions | “Show target sentences, source pages, excerpts and reuse/import decisions before completing the authorized update.” |
| Check a handoff | “Check this Word/library pair, list missing attachments, and compare them with my independent source PDFs. Report static checks separately from actual Word tests.” |
| Permanent master project | “Check the candidate against the project configuration, protecting the listed documents and groups. Preserve the master path and report the findings first.” |
| Convert static citations | “Verify each reference and convert static citation numbers to official EndNote CWYW fields on a copy.” |

[Commands and troubleshooting](skills/cite-from-pdfs/references/workflow-and-troubleshooting.md) · [Handoff and master library](skills/endnote-cwyw/references/handoff-and-master-library.md) · [Historical benchmarks](docs/comparison.md) · [Related tools](docs/landscape.md) · [MIT License](LICENSE)
