# Batch import from titles, DOIs, PMIDs or NBIB

Trigger when the user explicitly asks to add the supplied papers to EndNote. A request to search, summarize or recommend papers alone does not authorize bulk addition. Once addition is authorized, routine metadata lookups and preparing the candidate are part of the task; do not repeatedly ask for permission. Use the same permanent project config and all registered protected manuscripts.

## Separate metadata from full text

PubMed provides MEDLINE/NBIB bibliographic records through ESearch and EFetch. This is independent of publisher PDF access. For an article absent from PubMed, Crossref DOI metadata can supply RIS and EndNote tagged ENW instead. Do not invent a PMID or label Crossref JSON as NBIB. A source can still be missing, ambiguous or temporarily unavailable; account for those rows rather than promising every title will resolve automatically.

NCBI MEDLINE text can transliterate author accents. The helper also checks the same records in PubMed XML and uses its full Unicode author names and abstract for RIS/ENW, retaining the original MEDLINE separately. Identity and author-list disagreement beyond character normalization requires review. For an exact title uniquely identified through Crossref, its confirmed DOI is queried again to recover the PubMed record where available; this avoids combining inconsistent provider variants silently.

`scripts/bibliography_batch.py` supports UTF-8 text (one title, DOI or PMID per line), JSON arrays of strings/objects, and existing `.nbib`. An object can include `title`, `doi`, `pmid`, `year` and `first_author_family`. Do not strip numbered reference-list prefixes blindly; normalize the input and retain its original form as provenance when that is necessary.

```json
[
  "PMID: 12345678",
  "10.5555/example-doi",
  {"title": "An exact descriptive paper title", "year": "2024", "first_author_family": "Example"}
]
```

The values above illustrate syntax, not real papers. Prefer identifiers whenever available. Title searches require an exact normalized title and a unique match among the bounded returned candidates; short generic titles need author/year or a stronger identifier. Every supplied additional constraint must match. Conflicting identifiers, multiple matches, unsupported publication types and retraction flags need review. Automatic journal import does not recast books, chapters or preprints as journal articles.

## Collect and inspect

```powershell
conda run -n base python -B -X utf8 <skill-dir>\scripts\bibliography_batch.py collect `
  --project-config <project.json> --input <papers.txt> --output-dir <new-batch-dir>
```

Use `--offline` for a supplied NBIB or previously cached responses. Network calls use direct connections by default without changing global proxy settings. After a recorded direct-connection failure, `--proxy-fallback` permits retry with the current proxy environment preserved. `--email` supplies a contact parameter to NCBI. Requests have bounded retries, a 20-second timeout, an 8 MiB response ceiling and at least 0.4 seconds between attempts; coordinate separate jobs sharing an IP. Do not start a large batch without its explicit execution authorization. Progress reports processed/total records.

The fixed index owns `bibliography-cache/` and `bibliography-history/`. Unchanged queries reuse verified cached responses; `--refresh` archives the previous response before updating. Receipts record retrieval time, URL, transport, original input, hashes and every requested row. A cached record is not claimed to be newly fetched. No secrets/API keys are put in receipts.

Within a verified duplicate group, the importer may fill a missing field from another input and records which input supplied it. Different nonempty author lists, abstracts or other bibliographic fields require review before any native import. Original input records remain in the manifest alongside the canonical records chosen for import. This prevents a duplicate with an empty abstract from replacing the only complete abstract.

On complete resolution, a new batch directory contains:

- `manifest.json`: requested/resolved/unique counts, every input row, identity decisions, duplicate aliases, full metadata and provenance.
- `pubmed.nbib`: original PubMed MEDLINE records only, deduplicated, including the provider's original spelling/transliteration. It may cover a subset of the combined batch; `nbib_count` states its size. Prefer the companion RIS/ENW when preserving XML Unicode author spelling matters.
- `references.ris`: all resolved unique records, for the Reference Manager (RIS) filter.
- `references.enw`: all resolved unique records, for EndNote Import. Abstracts are retained in full, without the PDF-catalog excerpt limit.
- `source-input.*`: a byte-preserving copy of the supplied list or NBIB.

If any requested row remains unresolved or identity grouping conflicts, the manifest is `REVIEW`, exit status is 2, and import files are withheld. Resolve those rows or obtain an explicit revised scope; do not call a partial batch complete. Provider metadata can be imperfect: keep original records and verify any important missing field from an authoritative source.

## Deduplicate and import on a separate library

```powershell
conda run -n base python -B -X utf8 <skill-dir>\scripts\library_registry.py sync --project-config <project.json>
conda run -n base python -B -X utf8 <skill-dir>\scripts\bibliography_batch.py plan-import `
  --project-config <project.json> --manifest <batch-dir>\manifest.json --output <new-plan.json>
conda run -n base python -B -X utf8 <skill-dir>\scripts\bibliography_batch.py import-candidate `
  --project-config <project.json> --manifest <batch-dir>\manifest.json --output-dir <new-candidate-dir>
```

Normal close of EndNote is required for planning against a fresh library and native import. The planner reuses existing equivalent records, prioritizes IDs actually used by all registered Word files and otherwise selects the largest ID. It collapses verified within-batch repeats before native import. A matching record only in Trash requires a restoration decision; it is not silently reimported under a new ID. Frozen document/config/manifest hashes guard the operation.

The importer uses the existing verified-target EndNote import dialog on a copied `.enl + .Data`; it does not write proprietary tables. It checks new identities, old records, groups and attachment links/bytes. For new canonical records it also reads back the entire author list/order, title, journal, year, DOI/PMID, volume/issue/pages and full abstract, and computes the library duplicate plan again. Its result remains `CANDIDATE_IMPORTED_REVIEW_REQUIRED`, with native reopening/Word refresh reported separately. It does not automatically merge existing duplicates or publish the master. Follow [persistent maintenance](persistent-library.md) for verified deduplication receipts, and the authorized protected-master publication workflow for promotion. After publication, sync, diagnose all protected Word citations, and preserve the metadata-import receipt alongside dedup history.

There is no computer-use step for list resolution, metadata export, cached search or import planning. Native import uses targeted controls and can fall back to bounded computer use when the installed EndNote version prevents reliable control identification. Do not fall back to guessing control coordinates or writing the database.

If reliable computer-use is unavailable too, use [manual handoff](manual-handoff.md): prepare a verified missing-records-only delta and a candidate library, then give exact paths, the matching import filter, expected count and a save/close stop condition. The all-resolved batch export is not necessarily that delta. Inspect the saved library before any retry, verify actual imported identities and metadata, and continue the same permanent index and dedup history. User-reported completion alone does not establish import success.

## Later content cards and real citations

Metadata import is not scientific reading. When full text becomes available, attach/discover it, invalidate the old title/abstract basis, read every page including figures/tables, and author the [full-text card](knowledge-cards.md). Only genuinely unavailable full text permits a clearly labelled title/abstract card. Preserve the stable EndNote ID and previous card version. Before inserting a citation into Word, verify that the actual source supports the manuscript's claim.

## Primary API documentation

- [PubMed: exporting NBIB](https://pubmed.ncbi.nlm.nih.gov/help/#export-citations-into-citation-management-software).
- [NLM: E-utilities formats and parameters](https://www.nlm.nih.gov/dataguide/eutilities/utilities.html), including PubMed `rettype=medline&retmode=text`.
- [NCBI usage and rate limits](https://eutilities.github.io/site/API_Key/usageandkey/).
- [Crossref metadata retrieval and format negotiation](https://www.crossref.org/documentation/retrieve-metadata/content-negotiation/).
