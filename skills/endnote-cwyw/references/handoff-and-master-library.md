# Read-only handoff and permanent-library checks

Use this route when someone is sending a manuscript with its EndNote library, or a project has one permanent library used across several manuscripts. Keep both skills adjacent because the checker reuses `cite-from-pdfs` identity rules. It does not format Word, repair attachments, deduplicate records, merge metadata, or publish a candidate into the primary library.

## Handoff: what actually agrees

Read [mixed citation review](citation-review.md) for Word-only input, two-draft comparison and examples. Even when all required checks pass, a possible handwritten citation in a delivery or protected document raises a review warning. Inspect the occurrence list and any protected document named in the warnings before clearing the handoff.

Close the chosen library normally. Keep its `.enl` beside its matching `.Data` folder. Run against the intended closed delivery copy:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\audit_handoff.py `
  --docx <delivery.docx> --enl <delivery-library.enl> `
  --report <new-handoff-report.json>
```

The checker copies `sdb.eni` to a temporary snapshot, rejects a pending non-empty journal/WAL, and queries the copy read-only. It binds each citation's embedded library ID, record number and bibliographic identity to an active record. The report identifies the paragraph and record at each citation. It checks the input hashes again before finishing. Snapshot consistency does not prove that a native application is closed, so close EndNote normally before the audit.

The attachment inventory distinguishes these states:

| State | Meaning |
|---|---|
| PRESENT | The internal PDF passed the basic file checks. For cited records, open_check records whether PyMuPDF could load page one (PASS) or was unavailable (UNVERIFIED). Paper content remains unverified. |
| EMPTY_PDF / INVALID_PDF / SUSPECT_PDF | Empty file, wrong type, malformed trailer, or repair needed. Inspect the original and replace only on a verified copy. |
| LOCKED_PDF / UNREADABLE_PDF | A password is required or the file could not be read. These do not satisfy a required attachment check. |
| `MISSING` | An internal path is recorded but its file is absent. |
| `EXTERNAL_PATH` | The link is absolute, drive-qualified or a URL. It is recorded but never followed by this checker. |
| `UNSAFE_PATH` / `UNSAFE_LINK` | Traversal, symlink or reparse-point paths are not followed. |
| `NOT_PDF_FILE` / `INVALID_PATH` | The link does not identify a supported local PDF file. |
| `orphan_pdf_files` | Local PDFs have no matching stored link. The checker does not guess their record owner from a filename. |

An old missing or external attachment produces `REVIEW`, not a blanket failure of unrelated valid citations. Use `--require-cited-pdf` when the delivery contract requires every cited record to have an internal PDF. Missing files for those cited records then fail the required check; unrelated missing PDFs remain visible warnings.

An unreadable PDF directory stops the audit with its path and an incomplete-inventory error. A silently skipped directory cannot produce `PASS`.

To establish that an attachment contains the exact independently supplied file, name that source explicitly:

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\audit_handoff.py `
  --docx <delivery.docx> --enl <delivery-library.enl> `
  --source-pdf "7=<independent-source.pdf>" --require-cited-pdf `
  --report <new-handoff-report.json>
```

Repeat `--source-pdf RECORD=PATH` for additional files. Each ID must appear in the audited manuscript. Source files must be outside the audited `.Data` folder. The checker compares SHA-256 bytes, not filenames. This establishes equality to the supplied file; the operator still establishes that the independent source belongs to the intended paper. It does not assess whether that paper supports the scientific claim. No supplied source means `source_pdf_verification: UNVERIFIED`.

Default inventory does not hash all PDFs: it checks paths and hashes the files needed for explicitly supplied source records. Adding `--baseline-enl` also reads and compares previously present linked PDF bytes, which can take time for a large library. Do not run a broad whole-library comparison when a bounded handoff audit is sufficient.

## Baseline preservation

Add `--baseline-enl <closed-baseline.enl>` to compare:

- The library ID and complete database rows of already cited records present anywhere in the baseline, including Trash. An old trashed record is not treated as a newly imported ID.
- Existing attachment-link relations, including old missing links.
- Selected group definitions and membership; without project configuration, all baseline groups are checked.
- The bytes of previously present linked PDFs.

New current-document citations whose IDs are completely absent from the baseline are allowed. IDs from configured historical `protected_docx` documents must already be present in the baseline: otherwise their preservation cannot be established and the project check fails. The report separates baseline-active, baseline-inactive, new current-document and absent historical protected ID sets. These checks preserve existing information; they do not turn pre-existing missing PDFs into restored files. They do not cover all files in `.Data`, nor do they validate an authorized deduplication keeper mapping. A deduplication task that changes group memberships requires its own explicit mapping audit.

## One permanent library per project

Use a project-owned JSON file, outside the generic skill, to declare the permanent library and the manuscripts that must still resolve. Example paths below are illustrative:

```json
{
  "schema": "endnote-project/1",
  "canonical_enl": "Library/Project.enl",
  "protected_docx": ["Manuscripts/current.docx", "Manuscripts/previous.docx"],
  "required_groups": ["Project"],
  "expected_style": "Nature"
}
```

Relative paths resolve against the JSON file's directory. `protected_docx` must explicitly name at least one document; the checker never assumes all historic manuscripts have been protected. `required_groups` lists exact names and may be empty. Omit `expected_style` if no output style is required.

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\audit_handoff.py `
  --docx <candidate.docx> --enl <candidate-library.enl> --role candidate `
  --project-config <project.json> --report <new-candidate-check.json>
```

The roles are:

- `primary`: the path must equal the configured permanent `.enl`.
- `candidate`: a separate library under evaluation.
- `snapshot`: a separate delivery/archive copy; it is not a new primary library.

For a configured project, the permanent library supplies the baseline unless `--baseline-enl` names another explicit closed baseline. The checker validates protected documents against the candidate and checks complete protected rows, required groups, old links and already present linked PDF bytes against the baseline. A path-role mismatch fails. None of these modes writes back to the primary library, updates a CURRENT pointer, opens Office, or changes record numbers.

The broader maintenance workflow remains:

1. Freeze the current primary `.enl + .Data`, protected documents, project configuration and any existing CURRENT pointer; record hashes.
2. Create a separate candidate. A dated copy or delivery snapshot does not replace the permanent library.
3. For deduplication, first show the verified identity pairs and keeper mapping. Protect the record IDs referenced by every named protected document. Multiple protected IDs for one work require a deliberate decision; never merge them silently.
4. Keep filename-only matches unresolved. Preview fields and attachment links available only on the proposed discarded records. Removing duplicates does not itself merge Notes, PMID, abstract or PDFs.
5. Use recoverable Trash for approved removals and preserve a recovery map that includes original group memberships. Validate group unions under the exact approved mapping. Do not empty Trash as part of routine cleanup.
6. Check the candidate against the frozen source. Preserve raw failed checks; a native cache difference can be exempted only for the observed, hash-bound case. Missing proprietary collations means full SQLite `integrity_check` remains unverified.
7. Only a task that authorizes updating the primary library proceeds to controlled publication, with a full backup and verified `.enl + .Data` pair. Verify delivered hashes and update project CURRENT pointers or historical README labels consistently. This checker supplies evidence but does not perform publication.

## Read the status accurately

- `FAIL`: a required structural/identity/source-PDF/preservation/project check failed. Exit code 1; the report contains the details.
- `REVIEW`: required checks passed, but missing/external links, orphan files or other inventory warnings remain. Exit code 0; automation must inspect the status, not only the exit code.
- `PASS`: the requested read-only checks passed without inventory warnings. It does not imply every PDF has an independently verified source.
- Invalid input or an unstable snapshot stops with exit code 2. Existing reports are never overwritten.

The JSON separately exposes `document_audit`, `attachments`, `source_pdf_verification`, `baseline_preservation`, `project_contract` and `required_checks`. Native formatting, native reopening and native deletion/refresh/reinsertion stay `UNVERIFIED` because this command never performs them. Word can use embedded Traveling Library data, so a successful refresh alone is not proof that the selected external library is correct.

After a successful handoff audit, test the exact release candidate in isolated native Word/EndNote copies if the task requires editable-delivery acceptance. Record the package/script hashes and application versions, then check delete → update → save → close/reopen → reinsert → update. Preserve historical desktop evidence under the version actually tested; a new release does not inherit an older native PASS automatically.
