# EndNote interface map

On macOS follow the [Mac workflow](macos-cwyw-workflow.md). The Windows interfaces below describe the COM backend.

Use the existing tested surface rather than rediscovering controls on every task. This is an implementation inventory, not a claim that a complete public EndNote CRUD API has been discovered.

| Work | Preferred surface | Evidence/limit |
|---|---|---|
| Search, records, groups, Trash and identity | Frozen `sdb.eni`, read-only SQLite; persistent registry | Repository code inspected. Never write native EndNote tables directly. Proprietary collations can block full SQLite integrity checks. |
| Full-text/topic retrieval and cards | Local persistent FTS5 index, cached complete page sources | No Office or computer use needed. Card interpretation still requires actual reading. |
| DOCX fields, Traveling Library, media | ZIP/OOXML parsers and audits | No Word click needed; native behavior/visual layout remain separate. |
| Insert/update citations | Word COM `Application.Run("ENFormatBibliography")` via installed CWYW | Existing supported implementation; explicit target candidate library required. |
| Style selection | Change only an existing native `EN.Layout` style before the first macro; otherwise inspected `ENFormatBibliographyDlg` fallback | Direct route live-tested on Word 16 / EndNote 21. Private variable, not a stable public API. Check actual visible output as well as style name. |
| Several native tasks / agents | Persistent SQLite jobs, optional MCP stdio, shared Windows mutex and interruption receipt | [Native jobs](native-jobs.md). Same account/session; timeout blocks later jobs for review. Never blindly rerun or kill Office. |
| Bibliographic import | Existing native EndNote tagged import route (`sync_to_endnote.py`) | Copies library, verifies exact opened library, imports delta only and validates records after normal close. |
| Title/DOI/PMID list to importable metadata | PubMed ESearch/EFetch MEDLINE; Crossref JSON; local NBIB/RIS/ENW writers | `bibliography_batch.py`; complete input accounting and persistent cache. No PDF access or UI needed. |
| Select duplicate rows, merge fields, move to Trash | EndNote native controls with exact ID/selection verification; computer use if unsupported | No generic complete API is claimed or fabricated. Some project-specific Win32 operations were used historically; their old success is not acceptance for a new script/build. |
| Unexpected dialogs, unsupported records/layouts | Inspect state; computer use as bounded fallback | Stop blind retries and never terminate the user's pre-existing Word/EndNote processes. |
| No reliable computer-use, or user-only interaction | [Manual handoff](manual-handoff.md) with exact paths, minimal steps and a stated return point | Continue independent file/API work. Keep the matching library open through manual Word refresh/save; close EndNote normally before restarting the formatter. Inspect a live attempt separately. Verify saved library-record associations and identity before resuming. |

The lower-level `OnButtonPressed` callback was historically less reliable than the official macro route. Do not replace the macro with undocumented callbacks or synthetic EndNote fields merely to avoid the UI. Prefer the native message/control route only when the current PID, library path, control identity and completion can be verified; coordinate clicks remain a last resort.

Acceptance is version-specific: current package tests can establish indexing/planning/OOXML behavior on fixtures, while native format/reopen/refresh and visual QA require actual isolated Word/EndNote runs. Record unexecuted stages as `UNVERIFIED`.
