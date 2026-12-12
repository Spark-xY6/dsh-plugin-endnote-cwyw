# Contributing

Small, reproducible cases help most. Good first contributions include a citation layout from a different Word language, a false duplicate, or an EndNote style that produces several paragraphs per reference. Review existing issues before opening one.

1. Fork the repository and create a topic branch. Keep both skill directories adjacent.
2. Build a minimal synthetic example. For metadata, use invented records or a published DOI and your own example sentence. Describe the Word, EndNote, DSH and runtime versions, observed result, and expected result.
3. Run the checks below from the repository root on macOS or Windows. For changes to native import or formatting, also follow the licensed desktop recipe and report the citation and bibliography counts after each edit. Linux/macOS contributors can run the DSH package tests with Node.
4. Open a pull request with the regression case, fix and test results. State which desktop versions were actually exercised. Changes that relax record matching should include both a true duplicate and a similar-looking distinct publication.

On macOS use a verified Python 3.10+ environment and the same Node checks. Run `python -B -m unittest discover -s tests -p "test_*.py" -v`. Use a physical temporary directory path outside the checkout. Follow the [Mac workflow](skills/endnote-cwyw/references/macos-cwyw-workflow.md) separately on licensed test copies. Offline tests never require live Office applications.

```powershell
npm ci --ignore-scripts
npm test
conda run -n base python -m pip install -r requirements.txt
conda run -n base python -B -m unittest discover -s tests -p "test_*.py" -v
```

These Windows examples use conda `base`; use a deliberately configured interpreter for other environments. Skip dependency installation when the required packages are already present, and follow the machine's installation authorization policy. Do not change global runtimes as part of a test. Never attach libraries, manuscripts, full-text collections, screenshots with account details, or unredacted catalog/preview/audit JSON to public issues. An EndNote Traveling Library lives inside a DOCX and can disclose records even when visible text looks anonymous. An aggregate count or a short invented example usually reproduces the problem.

To contribute a comparison, give the same unmarked manuscript, old library and PDFs to independent sessions with and without the skills. Freeze the scoring key first. Report exact evidence pages, original and final library counts, target-record identity at each position, and the result after reopening, removing and reinserting a citation. For an existing utility, include a second run with the markers or mappings requested in its documentation. Publish aggregate outcomes and fixture construction instructions. [Frozen protocol](benchmarks/protocol.json) · [Comparative results](docs/comparison.md)

Code contributions use the project MIT license. Include original source and license notices for any new third-party code. [Desktop evaluation](docs/evaluation.md)
