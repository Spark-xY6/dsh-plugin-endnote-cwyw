"""Check a proposed quotation on its physical PDF page before library import."""

from contextlib import ExitStack
import json
import re
import unicodedata

try:
    import pymupdf as fitz
except ModuleNotFoundError:  # Early 1.24 releases only provided the legacy module.
    import fitz


_EVIDENCE_PUNCT_TRANS = str.maketrans({
    "‘": "'", "’": "'", "‚": "'",
    "“": '"', "”": '"', "„": '"',
    "–": "-", "—": "-", "−": "-",
    "\u00a0": " ",
})


def page_text(value):
    value = unicodedata.normalize("NFKC", value).replace("\u00ad", "").translate(_EVIDENCE_PUNCT_TRANS)
    return " ".join(re.sub(r"(?<=\w)-[ \t]*\r?\n[ \t]*(?=\w)", "", value).split())


def _words(value):
    # Compare Han characters individually and preserve signs, decimals and comparators.
    return re.findall(r"[\u3400-\u9fff]|[+\-]?\d+(?:\.\d+)?|[^\W\d_\u3400-\u9fff]+|[<>≤≥%]",
                      page_text(value))


def _near_copy_change(anchor, excerpt):
    """Detect a narrow edit inside otherwise matching text, not general entailment."""
    left, right = _words(anchor), _words(excerpt)
    if left == right or min(len(left), len(right)) < 4:
        return None
    prefix = 0
    limit = min(len(left), len(right))
    while prefix < limit and left[prefix].casefold() == right[prefix].casefold():
        prefix += 1
    suffix = 0
    while suffix < limit - prefix and left[-1 - suffix].casefold() == right[-1 - suffix].casefold():
        suffix += 1
    a, b = left[prefix:len(left)-suffix], right[prefix:len(right)-suffix]
    if not (a or b) or max(len(a), len(b)) > 2 or prefix + suffix < 3:
        return None
    if not (a and b) and not any(re.search(r"\d|[<>≤≥%]|[无未不非否]", w) or
                                 w.casefold() in {"no", "not", "never", "without", "only", "neither"}
                                 for w in a + b):
        return None
    return {"manuscript": " ".join(a), "excerpt": " ".join(b)}


def _source_key(row):
    return str(row["pdf_id"]), str(row["page"]), page_text(row["quote"])


def claim_review_issues(plan, verified_pages, previous_plan=None):
    """Keep a located quote visible even when the author must revisit the pairing."""
    previous = {}
    if previous_plan is not None:
        old = json.loads(previous_plan.read_text(encoding="utf-8-sig"))
        if not isinstance(old, dict) or not isinstance(old.get("insertions"), list):
            raise ValueError("Invalid previous citation plan")
        for i, item in enumerate(old["insertions"], 1):
            label = str(item.get("insertion_id") or f"C{i:02d}")
            if label in previous or not item.get("anchor_text") or not isinstance(item.get("sources"), list):
                raise ValueError(f"{label}: invalid or repeated placement in previous plan")
            previous[label] = (page_text(item["anchor_text"]), {_source_key(s) for s in item["sources"]})
    anchors = {str(item.get("insertion_id") or f"C{i:02d}"): item.get("anchor_text")
               for i, item in enumerate(plan["insertions"], 1) if isinstance(item, dict)}
    issues = []
    for page in verified_pages:
        label = str(page["insertion_id"])
        anchor = anchors.get(label)
        if not isinstance(anchor, str) or not anchor.strip():
            continue  # Placement validation already handles missing anchors.
        issue = {"insertion_id": label, "pdf_id": page["pdf_id"], "page": page["page"]}
        prior = previous.get(label)
        if prior and page_text(anchor) != prior[0] and _source_key(page) in prior[1]:
            issues.append(dict(issue, reason="CHANGED_ANCHOR_SAME_EVIDENCE", previous_anchor=prior[0]))
        delta = _near_copy_change(anchor, page["quote"])
        if delta:
            issues.append(dict(issue, reason="NEAR_COPY_DIFFERENCE", difference=delta))
    return issues


def _parse_page_spec(page: object) -> tuple[int, int] | None:
    if type(page) is int:
        return (page, page) if page >= 1 else None
    if isinstance(page, str):
        m = re.fullmatch(r"(\d+)-(\d+)", page.strip())
        if m:
            start, end = int(m.group(1)), int(m.group(2))
            if start >= 1 and start <= end <= start + 5:
                return (start, end)
    return None


def verify_plan_evidence(plan, selected):
    articles = {item["pdf_id"]: item for item in selected}
    verified = []
    pages = {}
    with ExitStack() as stack:
        documents = {}
        for index, placement in enumerate(plan["insertions"], 1):
            label = placement.get("insertion_id") or f"C{index:02d}"
            sources = placement.get("sources")
            pdf_ids = set(placement["pdf_ids"])
            rationale = str(placement.get("rationale") or "").strip()
            if not isinstance(sources, list) or not pdf_ids or not rationale:
                raise ValueError(f"{label}: supply a rationale and page evidence for each selected PDF")
            seen = set()
            for source in sources:
                if not isinstance(source, dict) or "pdf_id" not in source or "page" not in source:
                    raise ValueError(f"{label}: source evidence must be an object with 'pdf_id' and 'page'")
                pdf_id, page = source["pdf_id"], source["page"]
                page_span = _parse_page_spec(page)
                quote = source.get("quote")
                if pdf_id not in pdf_ids or pdf_id not in articles or page_span is None or not isinstance(quote, str) or not quote.strip():
                    raise ValueError(f"{label}: invalid source, physical PDF page or quotation")
                if pdf_id not in documents:
                    documents[pdf_id] = stack.enter_context(fitz.open(articles[pdf_id]["pdf_path"]))
                document = documents[pdf_id]
                p_start, p_end = page_span
                if p_end > len(document):
                    raise ValueError(f"{label}: {pdf_id} has no physical page {page}")
                span_parts = []
                for pno in range(p_start, p_end + 1):
                    key = (pdf_id, pno)
                    if key not in pages:
                        pages[key] = page_text(document[pno - 1].get_text("text"))
                    span_parts.append(pages[key])
                haystack = " ".join(span_parts)
                fragment = page_text(quote)
                if not fragment or fragment not in haystack:
                    raise ValueError(f"{label}: quotation not found on {pdf_id} page {page}")
                seen.add(pdf_id)
                verified.append({
                    "insertion_id": label,
                    "pdf_id": pdf_id,
                    "page": page,
                    "total_pages": len(document),
                    "quote": fragment,
                    "rationale": rationale,
                })
            if seen != pdf_ids:
                raise ValueError(f"{label}: missing page evidence for {sorted(pdf_ids - seen)}")
    return verified
