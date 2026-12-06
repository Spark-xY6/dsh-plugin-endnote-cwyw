# Optional qualify Nature citation profile

Use only when the user selects the qualify/thesis profile. Default: preserve the current EndNote output during revision, ask once whether to audit or optimize, and defer display polishing to the final version. Keep the answer in the project index rather than asking again each session.

## What survives EndNote refresh

Clarivate states that manually typed changes to Word citation/bibliography output are replaced by the next update. Persistent solutions are corrections in the actual EndNote record, an installed output style (`.ens`) and supported Edit & Manage Citations settings. A manual Word/OOXML change to the generated field result is a final display correction and may need reapplication after refresh. Word paragraph/style behavior also requires a native refresh test; do not assume it persists.

Source: [Clarivate: manual changes are overwritten](https://supportcenter.clarivate.com/s/article/EndNote-Manual-changes-made-to-the-citations-or-bibliography-are-overwritten-by-EndNote-in-a-document?language=en_US), checked 2026-12-06.

Prefer record/output-style corrections that survive refresh. If a requested rule is not expressible there, retain a refreshable master and perform the final bounded display adjustment on a separate candidate. Never flatten the only master. Converting a final delivery copy to plain text requires an actual user request; preservation of CWYW remains the default.

Record an actual user choice, for example:

```powershell
conda run -n base python -B <skill-dir>\scripts\library_registry.py format-policy --project-config <project.json> --choice defer_to_final --phase draft --profile qualify-nature
```

`optimize_now` records consent; it does not itself modify the document. First perform the final library update/native refresh, then optimize the candidate, audit its fields/media and inspect the final Word rendering. A later refresh invalidates a display-only finalization receipt.

## Verified source and exact scope

Source: 北京大学生命科学学院《研究生毕业论文写作规范自查清单》，2026-05-07 edition, three pages. Citation rules are on pages 2–3, plus page 1 item 18 and page 3 punctuation/range rules. SHA-256: `1251a995c083e468542be680882bb77fa40cffa15ea78adc8d283cb50224e04c`. The original was inspected as text and rendered PDF during this update. The source document is not redistributed in this public plugin.

| Requirement | Apply/check |
|---|---|
| Nature-style numeric citations | Superscript numbers, **before punctuation** under this profile, including English sentences. Do not inherit the generic insertion route's after-English-period default. |
| Author names | Surname and spaced initials, e.g. `S. F.`; use `&`, not `and`, at the required author separator. |
| Article title | Sentence case. Preserve gene/protein symbols, proper nouns, acronyms, species and chemical notation; do not lowercase everything blindly. Review biological typography in context. |
| Journal | Conventional correctly punctuated abbreviations, italic; initial capitals while retaining exceptions such as `eLife` and `iScience`. Verify journal identity rather than guessing abbreviations. |
| Volume/issue | Volume bold upright; issue may be omitted. The checklist's note literally says “期号为加粗正体”, but its preceding rule and example use volume `18`; treat this as an explicitly documented wording inconsistency, not a reason to bold an arbitrary issue number. |
| Pages/year | En dash `–` for a numeric page range, not hyphen `-`; year in English parentheses; no punctuation between the page range and year. Preserve actual article/e-page identifiers rather than inventing page ranges. |
| DOI | Omit DOI in the displayed reference when formally published; keep it for online-ahead-of-print items without final publication details. **Keep DOI in the library and index** for identity/deduplication. |
| Font/layout | Follow the designated template; English/numbers Times New Roman. Bibliography paragraphs use exact 16 pt line spacing and justified alignment. Do not invent a font size absent from the current template. |
| Coverage | No duplicate bibliography entries; every listed item is actually cited in the document. Verify IDs and identities as well as visible numbering. |
| Punctuation | English parentheses and punctuation in English references; check ranges and biological italics. |

The profile is guidance for a bounded audit/final edit, not a claim that every rule is already enforced by a standalone automatic formatter. In particular, sentence-case exceptions, ahead-of-print status, journal abbreviations and biological italics need record/source review. Automatic structural checks and actual Word typography inspection are separate evidence.
