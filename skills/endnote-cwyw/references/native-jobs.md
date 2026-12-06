# Persistent native jobs on Windows

Use `scripts/native_jobs.py` when several agents or tasks need the same Word/EndNote desktop. It exposes a local CLI and an optional MCP stdio server. The queue persists across clients; it does not replace the permanent literature index or choose a library for the user.

## Start with the registered library

Reuse the project's exact `.enl`, paired `.Data`, fixed index and protected documents. If unknown, follow `first-use.md` before submitting. Supply the exact **candidate** library for every formatting job. The current native formatter requires EndNote closed before it opens and verifies that library itself. Probe results describe prerequisites; they do not prove a native macro has run.

All cooperating clients must use the same Windows account/session and state directory. The default is `%LOCALAPPDATA%\EndNoteCWYW`; `ENDNOTE_CWYW_STATE_DIR` may select one absolute shared directory outside skills and `.Data`. Do not create a new dated state directory on each return. Windows named mutex `Local\EndNoteForWordAgentBridge` also coordinates compatible upstream operations. This is same-session coordination, not a cross-machine lock.

## CLI and optional MCP

Use the verified Windows conda `base` interpreter. Keep both skill folders together.

```powershell
conda run -n base python -X utf8 <skill-dir>\scripts\native_jobs.py probe --enl <candidate.enl>
conda run -n base python -X utf8 <skill-dir>\scripts\native_jobs.py submit --request <request.json>
conda run -n base python -X utf8 <skill-dir>\scripts\native_jobs.py run
conda run -n base python -X utf8 <skill-dir>\scripts\native_jobs.py status --job-id <returned-id>
```

The request JSON contains `input`, `output`, `enl` (absolute paths), `style`, and applicable `expect_main`, `expect_references`, `expect_record_ids` (array of integers), `require_superscript`, `timeout`. Outputs must be new paths. Submission freezes the source, `.enl` and database hashes; changed inputs stop before execution. An identical submission returns the existing job rather than launching a second writer.

For a compatible MCP client, run the same interpreter with `-B -X utf8 <skill-dir>\scripts\native_jobs.py serve`. The transport is newline-delimited JSON-RPC on stdin/stdout, with no HTTP listener. Configure it explicitly in the selected client; this skill does not silently change global MCP settings. Tools are `endnote_probe`, `endnote_submit_format` (its `parameters` object is the request above), `endnote_job_status`, `endnote_cancel_queued`, and `endnote_resolve_reviewed`. Running `serve` also processes queued jobs.

Native imports use the same mutex and durable desktop-operation receipt, but this version does not expose import as an MCP queue tool. Existing bibliographic import and dedup rules still apply.

## States and interruption

- `queued`: waiting; cancellation is safe and does not touch Word.
- `running`: one native operation owns the desktop; other jobs wait.
- `succeeded`: native formatter returned PASS and its output hash was checked. Independently audit record identity and inspect requested visible formatting before delivering.
- `failed_preflight`: frozen inputs or prerequisites failed before launching a writer.
- `needs_attention`: completion is uncertain; the queue stops. A timeout never proves the macro stopped. Do not repeat, kill Office, or edit the queue database to bypass this state.
- `reviewed`: an operator inspected the attempt, normally closed its applications, recorded what happened, and explicitly resolved the hold. It does not mean success and never automatically reruns the job.

To resume after attention, inspect the private receipt and exact desktop state. If manual work is needed, give real paths, the visible stopping point, whether to save, and what happens next. Lack of reliable computer-use must be stated plainly. After normal close and outcome checks, `resolve --note <actual-review>` requires no Word/EndNote, no active native owner, and no active known worker/child. Unknown child identity remains blocked for investigation. Submit a fresh candidate only after that review. Do not manufacture a successful automated receipt from a user-saved output.

## Style route and validation

The direct route edits only the existing `<Style>` element in an **EndNote-created** `EN.Layout`, before the first `ENFormatBibliography` call. It never creates citation fields or a new layout payload. This is a private document variable, not an advertised stable EndNote API. It was tested with Word 16 / EndNote 21; other versions require their own check.

The timing matters: editing this variable after the first macro was observed to change the saved style name while leaving numeric citations unchanged. A matching `EN.Layout` name alone therefore cannot establish that the style took effect. Verify actual citation and bibliography text, library identity, expected fields and absence of placeholders. For a known test, compare against explicit expected display strings; for arbitrary styles, inspect the native rendering.

If no recognized native layout exists, `auto` uses the owned Configure Bibliography dialog after native field creation; `--style-route dialog` explicitly chooses it. `--style-route layout` refuses an absent layout. Dialog messages have bounded waits and one asynchronous confirmation; an uncertain result is not resent. This bounded fallback has regression coverage, but its revised native click path was not re-tested in the v0.7.0 live experiment.

Read `audit_cwyw_docx.py` results by verification dimension. A frozen post-close database is required for identity; static package PASS, requested style name, queue completion and visual correctness are separate facts. Preserve failed attempts and bind acceptance to exact code/input/output hashes.

## Provenance

Selective reference: [felimet/endnote-for-word v1.6.0](https://github.com/felimet/endnote-for-word/tree/a7153dcbe084f9910264db765702c3d699e14781), MIT, Jia-Ming Zhou (Felimet). We retained the native COM/CWYW approach, compatible mutex name and existing-layout style idea, and added durable queue receipts, fail-closed locking, explicit library binding and conservative interruption review. We did not adopt process-killing cleanup, arbitrary per-document libraries, auto PowerShell installation, Zotero or alternative dedup rules. See repository `THIRD_PARTY_NOTICES.md` and the versioned native validation report.
