# Permanent library and reusable index

Use one project-owned configuration for repeated agent sessions. Do not put research data, indexes, PDFs or receipts inside the skill or plugin. The following paths are illustrative; resolve relative paths beside the configuration:

```json
{
  "schema": "endnote-project/1",
  "canonical_enl": "Library/Project.enl",
  "index_dir": "ReferenceIndex",
  "protected_docx": ["Manuscripts/current.docx", "Manuscripts/previous.docx"],
  "required_groups": ["Project"],
  "expected_style": "Nature"
}
```

`pdf_dir` optionally identifies an external collection; otherwise the paired `.Data/PDF` is used. With no cited manuscripts, explicitly declare `protected_docx: []` and `uncited_library: true`. Do not pretend that a single current manuscript protects every historical draft. A missing/unsupported protected document stops the index update instead of silently losing its references. Register additional documents before maintenance. Removing previously protected documents is deliberately not automated.

## Return-session sequence

1. Read the config and existing `index.json`; use `status` to inspect the permanent paths and saved formatting preference. Search can read the cached index while Office is running. Actual insertion/repair uses a fresh verified library snapshot.
2. Save and close EndNote normally. `sync` hashes the current `.enl`, database and protected DOCX files. It reuses unchanged records/documents, invalidates parsing after code changes, keeps immutable database snapshots and old index generations, and recomputes the duplicate plan. It never writes the EndNote database. A writer lock prevents concurrent sidecar updates; do not remove a lock until its owner is known to have stopped.
3. Search existing cards; read missing full text only once, save its authored card, then reuse it with source-hash checks. Keep PDF search caches and card sources distinct: a 30-page search excerpt cannot satisfy full-text coverage.
4. Prepare library/Word candidates through the existing official import/CWYW routes. Pass the same `--project-config` to `preview_import.py` and `apply_citations.py` so historical protected IDs actually enter their shared import planner. Check every protected document, not just the active manuscript, when choosing a keeper; preparation receipts also freeze the project/document hashes until publication.
5. Every library update includes the deduplication step below. Identity ambiguity, multiple cited versions, metadata/attachment merging or unsupported Word fields remain explicit unfinished items; do not discard them to obtain a clean report.
6. After an authorized publication, sync again, diagnose every registered document, audit the delivered `.enl + .Data` and Word, and report actual native/visual checks separately.

```powershell
conda run -n base python -B <skill-dir>\scripts\library_registry.py sync --project-config <project.json>
conda run -n base python -B <skill-dir>\scripts\library_registry.py search --project-config <project.json> --query "RNA decay m6A"
conda run -n base python -B <skill-dir>\scripts\library_registry.py plan-dedup --project-config <project.json> --output <new-plan.json>
```

The index contains raw and normalized records, active/Trash states, groups, attachment links, protected citation identities, source hashes, formatting preference, knowledge cards and dedup history. `search.sqlite3` is a separate derived FTS5/BM25 text index, updated only for changed record/card/source fingerprints. This is persistent local text/topic retrieval, not an unverified claim of vector embeddings or automatic scientific understanding. Search results provide the ID, paper identity, card coverage, provenance and manuscripts that use it.

## Deduplication contract

Use DOI/PMID with corroborating metadata or complete compatible title/author/year evidence. Conflicting identifiers, different versions (for example preprint versus journal paper), fuzzy-only matches, short ambiguous titles and filename-only matches are review cases. Every member of a duplicate component must be equivalent to every other member; a title-only bridge must not join different papers.

- Exactly one actually cited record: retain it, even when another ID is greater.
- No cited records: retain the greatest numeric record ID in that library.
- Several actually cited records: retain all until a specific migration of all affected Word documents is agreed and tested. This is an explicit deferred duplicate, not completed deduplication.
- Preserve unioned groups, unique Notes/abstract/PMID/metadata, all attachment relations and verified attachment bytes before moving discarded records to recoverable Trash. Default native Find Duplicates keeper choices are not this policy.

The helper generates a plan; it does **not** delete or rewrite EndNote SQL. Use EndNote-native operations for the exact reviewed IDs, preferably the verified native controls; use computer use only when needed. Keep before/after frozen snapshots, native operation logs and an independent post-audit. Do not empty Trash.

### Resolve a false duplicate once, then reuse the evidence

Same-title articles, an original and its erratum, and separately published language versions must not be merged merely because the title matches. Inspect primary bibliographic sources for each record. Save an `endnote-pair-review/1` JSON with the exact `library_id`, two sorted `record_ids`, `record_sha256` (the registry's `signature(record)` for each complete indexed record), `decision: "distinct_publications"`, a specific `reason`, and two `evidence` entries. Each entry names its `record_id`, matching `doi`, primary source `url` and inspected `finding`.

`record-review --project-config <project.json> --review <review.json>` stores that checked decision in the sidecar, archives the previous index and keeps both records. The plan separates `reviewed_distinct` from unresolved `review`. A changed record fingerprint automatically returns the pair to review; rerunning an unchanged decision is idempotent. This narrow path requires two different, non-conflicting DOIs and cannot override equivalent records or authorize deletion. The command validates the receipt structure and identity, not the truth of a webpage: the agent must actually inspect the source before recording it. It does not change the separate import planner's identity rules.

For filename-only internal notes, recover both linked files and compare verified bytes/content before deciding. One external file with that name does not prove two missing attachments were identical. Keep `exists: false`, `bytes: null`, `sha256: null` for missing files; zero bytes describes an existing empty file. Internal notes and AI-generated reading plans are not primary literature to cite as papers.

`record-dedup` accepts an unchanged generated plan, the frozen post-operation snapshot and an independently produced JSON receipt containing `plan_sha256`, `before_sha256`, `after_sha256`, and actual `PASS` values for `native_trash`, `metadata_preservation`, `attachment_bytes`. Never write these PASS values merely to satisfy the command. The helper additionally verifies active/Trash transitions, identity, group unions and retained attachment links. The receipt is evidence of work already performed, not an execution command or a replacement for attachment-byte checks.

```powershell
conda run -n base python -B <skill-dir>\scripts\library_registry.py record-dedup --project-config <project.json> --plan <plan.json> --after-snapshot <after.eni> --receipt <post-audit.json>
```

Mappings begin as `staged`. Only a subsequent `sync` observing the exact post-operation database at the canonical path promotes them to `published`; candidate cleanup alone is not claimed as the cause of a master-library deletion. Historical cards are retained under their original IDs and linked to the surviving ID for consolidation. Never overwrite differing card interpretations silently.

## Missing citations and actual Word repair

`diagnose --docx <old.docx>` distinguishes active matching records, foreign libraries, identity mismatches, Trash/missing records without a proven cause, and `DEDUP_REPAIR_AVAILABLE` backed by published history. Follow alias chains to an active, identity-verified keeper; reject cycles and mismatches. An unrecorded deletion cannot be reconstructed from a matching title alone: inspect historical receipts/backups and Traveling Library metadata, then record a separately audited migration.

```powershell
conda run -n base python -B <skill-dir>\scripts\library_registry.py diagnose --project-config <project.json> --docx <old.docx>
conda run -n base python -B <skill-dir>\scripts\library_registry.py prepare-repair --project-config <project.json> --docx <old.docx> --output <temporary-candidate.docx>
```

The repair result is **not a finished CWYW document**: it contains verified temporary citations for the official `ENFormatBibliography` macro. Run the existing formatter with the explicit candidate library, independently audit IDs/metadata/media, and test reopening and refreshing when required. Original Word remains unchanged. Prefix/suffix overrides, notes, simple fields and tracked citation revisions that the helper cannot preserve stop automatic repair.

If a candidate is later published after intervening master edits, the exact-hash promotion will not occur. Reconcile that state explicitly; do not relabel a staged map as published by hand.
