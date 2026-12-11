# Full-text literature cards for future agents

The goal is to continue real manuscript maintenance without rereading a whole collection every session. Cards belong to the permanent project index. A card is identified by library identity, record ID and bibliographic identity, with immutable source hashes. Preserve prior card versions and link retired duplicate IDs to their verified keeper.

## Full text first, without shortcuts

1. Search existing cards by topic, methods or claim. Expand concepts into English/Chinese synonyms when useful. Inspect coverage and provenance before using a hit; metadata-only search is not a finished card.
2. For a missing/stale card, inspect internal and local external PDF attachments and explicitly supplied sources. If accessible full text exists, use it. Do not choose an abstract because the paper is long or difficult. Full text includes all article pages and available relevant supplementary material; read figures/tables visually when their information is not in extracted text.
3. `card-source` extracts **all pages**, with no 30-page cutoff, stores the page text and SHA-256, and prints page/total progress. Repeat calls reuse unchanged source bytes. It does not claim that a model read or understood the paper.
4. Read the entire extracted source and relevant page images. Write a concise but substantive card describing the research question, biological objects/context, design/method, central findings, limitations/alternatives, and which manuscript claims it can or cannot support. Retain actual quantitative/conditional distinctions when they matter. Add reusable topic keywords and synonyms.
5. Only when full text is absent may the card use title/abstract, explicitly stating what cannot be established without the full paper. Missing attachments are not readable full text. An unresolved external attachment blocks silent fallback. Scanned/locked/incomplete text requires OCR or source review; it cannot pass as full-text read. Add the corrected readable PDF as an explicit source without overwriting the original.
6. `annotate` validates the exact source receipt, required sections, declared coverage of every physical page, figures/tables review, and page-specific verbatim evidence. The agent must actually perform those reviews; the boolean/coverage list is an attestation, not permission to claim unseen pages. Quote matching validates location, not scientific support.

```powershell
conda run -n base python -B <skill-dir>\scripts\library_registry.py card-source --project-config <project.json> --record-id 123
conda run -n base python -B <skill-dir>\scripts\library_registry.py annotate --project-config <project.json> --record-id 123 --card <authored-card.json>
```

Optional `card-source --pdf <actual-source.pdf>` supplies a verified local full text when no suitable internal attachment exists. Verify the paper identity first; the tool does not infer it from a filename. Do not download full text or upload a corpus to an embedding service without the appropriate task scope.

Authored card schema (illustrative values, not a real literature result):

```json
{
  "source_sha256": "exact hash returned in card source",
  "basis_kind": "fulltext",
  "summary": "Two or three connected sentences explaining the contribution and its conditions.",
  "research_question": "What was compared, in which biological system, and why?",
  "methods": "Design, measurements and important controls relevant to interpretation.",
  "main_findings": "Supported results, direction and magnitude where meaningful.",
  "limitations": "Scope, alternatives and what this paper does not establish.",
  "citation_uses": "Specific claims this paper can support; claims it should not support.",
  "topics": ["RNA stability", "RNA 稳定性"],
  "pages_read": {"exact PDF SHA256": [1, 2, 3]},
  "figures_tables_reviewed": true,
  "claims": [{"claim": "A supported statement", "quote": "A short exact excerpt", "pdf_sha256": "exact PDF SHA256", "page": 2}]
}
```

For title/abstract-only cards use `basis_kind: title_abstract`, preserve the same substantive sections but write “not established from the available abstract” when appropriate; each quoted claim must occur in that title/abstract. Never fill missing methods/results with guesses.

## Returning to a card

`search` updates only changed rows in persistent `search.sqlite3`; it searches title, abstract, full cached page text and authored topics/sections. No vector service is required. It returns the record ID, DOI, card status, source location and protected Word files that already use the paper. `NOT_AUTHORED` means metadata/text has been indexed but a substantive reading card is still missing. `STALE` requires renewed source review; a newly available PDF upgrades an old abstract-only card. Card sources and quotes are private project data and must not enter the public plugin.

Before inserting a citation, verify the current canonical library ID and active record against the frozen snapshot, then verify the intended claim against the saved page and context. Use the official CWYW route. After new reading, save the new card or correction; after deduplication, preserve older source cards and consolidate their content against the keeper instead of discarding knowledge.

## Focused retrieval (0.9.0)

`search` now includes author names. The existing default `--match any` keeps broad OR retrieval. Use `--match all` to require every query token, or `--match phrase` for an ordered phrase. `--author`, `--year-from` and `--year-to` filter before `--limit`; year boundaries are inclusive. Missing or unrecognized years remain searchable without year bounds and are counted explicitly when a year filter excludes them. Query punctuation is treated as text, not raw FTS syntax.

Hits can include up to three `matched_evidence` locations from current PDF sources: physical page, PDF SHA-256, source file, character offsets and a verbatim excerpt of at most 360 characters. This is a location to inspect, not an authored claim or a complete reading card. Multi-column extraction may interleave text. Inspect the page and surrounding context before citing it.

PDF bytes and source provenance are checked before indexing or returning page evidence. A refreshed source excludes the old card's authored text until a card is written against that exact source hash. Historical summaries inherited through an explicit dedup alias remain available for review; they are not promoted to current evidence. On upgrade, search rows rebuild once. Changed parser versions may require `card-source` refresh and renewed card review; do not silently bless old cards or reset the project index.
