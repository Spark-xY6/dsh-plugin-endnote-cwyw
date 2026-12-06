# Windows EndNote CWYW: Proven Path and Failure Notes

When the model cannot reliably use the desktop, follow [manual handoff and resumption](manual-handoff.md). Give the exact library/document paths, necessary clicks, visible stop condition and next assistant action. The automated formatter requires EndNote closed before it opens the candidate itself. A still-valid current attempt may remain open for inspection; a manual Word refresh must keep the matching library open through refresh and save. Audit saved record associations even when the displayed citation numbers look correct. User-saved output is audited separately, not substituted for a successful native automation receipt.

## Contents

1. Proven insertion mechanism
2. Field topology and validation
3. EndNote database evidence
4. Word and EndNote process handling
5. Output-style handling
6. Recovery and fallback boundaries
7. Audit scope and versioned acceptance

## 1. Proven insertion mechanism

The reliable route is Word automation plus the macro installed by EndNote's CWYW add-in:

1. Put one or more unformatted citations in the DOCX, for example:

   ```text
   {Example, 2024 #1; Sample, 2025 #2}
   ```

2. Save and close EndNote normally, then pass the exact candidate library using `--enl`; the formatter opens and verifies it before formatting.
3. Open the candidate in a dedicated Word instance.
4. Invoke:

   ```python
   application.Run("ENFormatBibliography")
   ```

5. Pump COM messages and wait until temporary citations disappear and the expected EndNote fields and bibliography stabilize.
6. Save to a new DOCX path.

A historical isolated two-record test of this route produced three Word fields: one main `EN.CITE`, one nested `EN.CITE.DATA`, and one `EN.REFLIST`. This is a field-topology example, not acceptance for the current script version. Keep the actual test receipt and code/package hash with each native run. The repository's versioned evaluation distinguishes historical results from current tests.

The lower-level `EndNote.WordAddin.Connect.OnButtonPressed` callback can be invoked with a fabricated Office `IRibbonControl`, but this was less stable and more prone to hidden-window and add-in-template conflicts. Prefer `Application.Run("ENFormatBibliography")`.

## 2. Field topology and validation

Do not equate the number of top-level citation positions, nested data fields, and unique references.

- A single-record citation often stores its complete `<EndNote>...</EndNote>` XML directly in the `EN.CITE` instruction.
- A grouped citation can use a top-level `EN.CITE` with base64-encoded EndNote XML in `w:fldData`, plus a nested `EN.CITE.DATA` field.
- One reference can appear at multiple main citation positions.
- One `EN.REFLIST` should span the generated bibliography.

Validate each count separately. Grouped and single citations can produce different nested field counts.

Evidence of a genuine citation includes:

- a Word field instruction beginning `ADDIN EN.CITE`;
- `<EndNote>`, `<RecNum>`, and full `<record>` metadata in the instruction or decoded `w:fldData`;
- corresponding record IDs in the `EN.Libraries` document variable;
- an `ADDIN EN.REFLIST` field;
- zero remaining `{Author, Year #Record}` placeholders.

Visible superscript numbers or a formatted reference list alone are not proof.

## 3. EndNote database evidence

EndNote stores the readable record database at:

```text
<library>.Data\sdb\sdb.eni
```

The `.enl` file is not the record table. Close EndNote cleanly, copy `sdb.eni` to the work area, freeze its hash, and use SQLite in read-only immutable mode. Relevant tables on the proven EndNote 21 library were `refs` and `groups`.

The `groups.members` BLOB layout was:

- bytes 0-3: non-member header data;
- bytes 4-7: little-endian member count;
- bytes 8 onward: little-endian 32-bit record IDs.

Require `len(blob) == 8 + 4 * count` and unique IDs. EndNote libraries can use proprietary collations such as `ENCIN_zh_CN`; a full SQLite integrity check may be unavailable. Report that limitation and instead verify schema, full table readability, counts, unique IDs, group membership, and the snapshot hash.

## 4. Word and EndNote process handling

Known blocking states:

- Word processes launched as `/Automation -Embedding` can be invisible, absent from the Running Object Table, and still hold `EndNote Cwyw.dotm` or EndNote initialization locks.
- Starting a second Word instance can trigger a hidden “file in use” dialog for `EndNote Cwyw.dotm`.
- EndNote can open an empty `New Library`, leaving Word waiting for library selection.
- Large documents can continue updating after the style dialog closes.

Safe handling:

- Enumerate processes and windows before live formatting.
- Pass the exact candidate `.enl` and verify its window, PID and database ownership.
- Use a dedicated candidate and a dedicated Word instance.
- Close only verified attempt-owned documents and processes normally. Unknown ownership or an unrelated window stops the operation.
- Never bulk-kill invisible Word processes without explicit approval.
- Keep the Word window visible during fragile automation so prompts are discoverable.

## 5. Output-style handling

Prefer the measured route in [native jobs](native-jobs.md): change only the style element of an existing EndNote-created `EN.Layout` before the first macro, then run the native formatter. A first implementation that edited the variable after the first macro saved the new name but retained numeric citations. Its test was rejected and the order corrected. Always inspect actual display text.

When no recognized native layout exists, use `ENFormatBibliographyDlg` to open EndNote's Configure Bibliography dialog. On the known Windows build, the style combo had control ID `5049` and the OK button had ID `1`. Verify ownership and exact item text. Messages have bounded waits; send confirmation once asynchronously, then inspect native completion. The revised timeout fallback has automated tests; its click path was not re-tested natively in v0.7.0. Stop for manual handoff if the result is uncertain.

Do not save as soon as the dialog returns. Wait until:

- the requested style appears in the `EN.Layout` document variable;
- field and bibliography counts are stable for multiple polling cycles;
- temporary citations are zero;
- style-specific display markers have appeared when applicable.

A style file existing on disk does not prove it is registered in the CWYW selector. If a custom style is unavailable, distinguish these states:

- genuine field creation succeeded;
- requested style selection failed;
- display correction remains pending.

## 6. Recovery and fallback boundaries

An RPC or COM re-entrancy exception may occur after EndNote has already formatted the document. Before rerunning:

1. Use the running Word application and verify both the exact candidate path and the attempt-owned Word process ID before recovery.
2. Inspect main citations, nested fields, reference list, bibliography count, placeholders, and superscript state.
3. If every invariant passes, use `SaveAs2` to a new candidate and audit the saved package.
4. If invariants fail, close only the attempt-owned document without saving and diagnose the prompt/process state.

Package-level OOXML edits are a last-mile fallback only. They can preserve genuine fields while correcting displayed bibliography text or an `EN.Layout` style name, but they do not update the EndNote database or rebuild Traveling Library metadata. Never describe package-only field fabrication as “direct EndNote insertion.”

If Word crashes after generating fields, keep the failed attempt's receipt. An AutoRecover file is usable only after its path, content and provenance tie it to the same attempt. Open it through native Word, save to a new candidate, and repeat the independent package/identity checks and reopen test. Recovery PASS does not replace format FAIL or prove another refresh is stable. Do not automatically modify system Office/VBA components while recovering a document.

For native list-control timeouts, the process's `Responding` state alone is insufficient. After a remote-buffer query times out, stop querying that process, retain/quarantine the buffer state, and do not repeat a mutation whose completion is unknown. A bounded read-only diagnosis and normal close/reopen of the exact candidate may recover the session. Recheck record identities before continuing.

Native open/close can change derived caches or internal state. Classify observed differences against frozen source/candidate hashes and retain the initial failure. An exception for one explained cache change is not permission to ignore arbitrary database, group, attachment or bibliographic changes.

## 7. Audit scope and versioned acceptance

`audit_cwyw_docx.py` reports `status_scope=requested_static_checks_only`. Read each `verification` entry:

| Entry | Required evidence |
| --- | --- |
| `package_structure` | Parsed ZIP/XML, resolved relationships, balanced body fields, nonempty parsed bibliographic records and requested counts/style |
| `reference_identity` | `--database` pointing to a frozen snapshot outside live `.Data/sdb`; matching library ID, active record and bibliographic identity |
| `media_preservation` | `--base`; symmetric media member and byte comparison |
| `package_changes` | `--base` plus repeated `--allow-changed-member` entries from the declared edit boundary |
| `native_format`, `native_reopen`, `native_roundtrip`, `visual_qa` | Actual native operations or inspection; the static auditor leaves them unverified |

An allowed package member can still contain unintended changes. For example, allowing `word/document.xml` does not prove non-target paragraphs or equations are preserved; compare those separately when the task requires them. Notes are currently checked only for remaining temporary citations; complete footnote/endnote field identity is unverified.

For release evidence, record the exact tested commit or code/package hashes, input hashes, environment versions, commands, date and stage results. A historical screenshot or earlier passing test remains useful history and does not establish acceptance for a new release. For end-to-end editability, test native format, save/close, reopen, delete/update, reinsert/update on isolated copies. State every stage not executed.

### Existing robustness features

- **`inspect_endnote_snapshot.py`:** filters `COALESCE(trash_state, 0) = 0` by default (`--include-trashed` overrides) and selects optional `electronic_resource_number` (normalized as `doi`), `abstract`, and `url` columns when present.
- **`format_cwyw.py`:** requires `--enl <target.enl>` for native operation, skips opening `ENFormatBibliographyDlg` if `EN.Layout` already holds the requested style, falls back to child `ComboBox` discovery if control ID `5049` differs across EndNote versions, and records unexpected `#32770` modal dialogs that stay visible for over 3 seconds. `--preflight-only` validates static inputs, not desktop health.
- **`audit_cwyw_docx.py`:** ignores `w:delText` deletions when scanning temporary citations, scans notes for temporary citations, and excludes bibliography heading paragraphs from entry counts. Its `--restore-media-out` route and the formatter's bounded media restoration retain raw evidence and re-audit the restored candidate. Missing/new media are investigated rather than silently grafted into a different layout. Visual checks remain separate.


