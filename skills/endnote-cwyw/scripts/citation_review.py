"""Read-only triage of visible numeric markers outside Word fields.

All positions are XML locations, never selection ranges for editing a DOCX.
Only the caller's existing EndNote parser supplies embedded identities.
"""
from __future__ import annotations

import re
from xml.etree import ElementTree as ET


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
RANGE_SEPARATORS = ",，、;；–—―−~～〜∼-"
NUMBERS = rf"[0-9０-９]+(?:\s*[{RANGE_SEPARATORS}]\s*[0-9０-９]+)*"
BRACKETS = re.compile("|".join(
    re.escape(left) + r"\s*" + NUMBERS + r"\s*" + re.escape(right)
    for left, right in ("[]", "［］", "【】")
))
RAISED = re.compile(NUMBERS)
UNICODE_RAISED = re.compile(r"[⁰¹²³⁴⁵⁶⁷⁸⁹]+(?:[,，–⁻~～〜∼-][⁰¹²³⁴⁵⁶⁷⁸⁹]+)*")
PAIR_INTERVAL_SEPARATORS = re.compile(r"[,，;；–—―−~～〜∼-]")
CITATION_CUE = re.compile(
    r"(?:参考文献|文献|引文|引自|参见|详见|\b(?:refs?|references?|cit(?:ed|ations?)?)\.?)\s*$",
    re.I,
)
INTERVAL_CUE = re.compile(
    r"(?:区间|范围|取值|跨度|幅度|风速|流速|速度|温度|湿度|浓度|深度|高度|长度|宽度|厚度|粒径|波长|频率|压力|压强|电压|电流|功率|质量|体积|时长|历时|"
    r"\b(?:range[ds]?|interval|within|between|span(?:ning)?)\b)"
    r"(?:\s*(?:为|在|是|约|达|处于|介于|of|is|was|were|from|[:：=]))*\s*$",
    re.I,
)
_UNIT_TOKEN = (
    r"(?:km|m|cm|mm|μm|µm|um|nm|pm|kg|g|mg|μg|µg|ug|ng|pg|mol|mmol|μmol|µmol|nmol|pmol|"
    r"L|l|mL|ml|μL|µL|uL|dL|s|ms|μs|µs|ns|ps|min|hr|hrs|h|day|days|d|"
    r"Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|J|kJ|MJ|kcal|cal|W|kW|MW|mW|V|kV|mV|A|mA|μA|µA|Ω|kΩ|MΩ|N|kN|"
    r"°C|°F|℃|℉|K|C|rad|deg|bp|kb|Mb|Gb|kDa|Da|U|IU|CFU|PFU|OD|rpm|cells?|copies|"
    r"米|千米|公里|厘米|毫米|微米|纳米|秒|分钟|分|小时|时|天|日|克|千克|公斤|毫克|微克|纳克|升|毫升|微升|摩尔|毫摩尔|微摩尔)"
    r"(?:[²³]|⁻¹|⁻²|⁻³|\^-?[123])?"
)
_DOT_UNIT_TERM = (
    r"(?:km|m|cm|mm|μm|µm|um|nm|kg|g|mg|μg|µg|ug|ng|mol|mmol|μmol|µmol|L|l|mL|ml|s|min|h|J|kJ|kcal|W|V|A|K)"
)
# Unit matching is deliberately case-sensitive so symbols like m/s, MHz, kPa, and L stay distinct from prose words.
TRAILING_UNIT_UNAMBIGUOUS = re.compile(
    rf"(?:{_UNIT_TOKEN}(?:/{_UNIT_TOKEN})+(?![A-Za-z])"
    rf"|{_DOT_UNIT_TERM}(?:[·⋅\s]+{_DOT_UNIT_TERM}(?:[²³]|⁻¹|⁻²|⁻³|\^-[123]))+(?![A-Za-z])"
    rf"|(?:°C|°F)(?![A-Za-z])|(?:℃|℉|wt%|vol%|mol%|%|‰)"
    rf"|(?:km|m|cm|mm|μm|µm|um|nm|s|L|l|K)(?:[²³]|⁻¹|⁻²|⁻³|\^-?[123])(?![A-Za-z])"
    rf"|(?:pm|nm|μm|µm|um|mm|cm|km|pg|ng|μg|µg|ug|mg|kg|pmol|nmol|μmol|µmol|mmol|mol|"
    rf"mL|ml|μL|µL|uL|dL|ps|ns|μs|µs|ms|min|hr|hrs|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|bar|atm|mmHg|"
    rf"kJ|MJ|kcal|kW|MW|mV|kV|mA|μA|µA|Ω|kΩ|MΩ|eV|keV|MeV|mM|μM|µM|uM|nM|pM|dB|ppm|ppb|rpm|bp|kb|Mb|kDa|Da)(?![A-Za-z])"
    rf"|(?:摄氏度|华氏度|开尔文|千米|公里|厘米|毫米|微米|纳米|千克|公斤|毫克|微克|毫升|微升|毫摩尔|微摩尔|摩尔|"
    rf"赫兹|千赫|兆赫|吉赫|千帕|兆帕|帕斯卡|分贝|焦耳|千焦|千瓦|毫伏|毫安|平方米|立方米))"
)
TRAILING_UNIT_WITH_CUE = re.compile(r"(?:us|m|s|g|L|K|V|A|W|J|N|h|米|秒|克|升)(?![A-Za-z])")
INTERVAL = re.compile(r"(?:\bCI|\bIQR|\b(?:confidence|credible) interval|置信区间|可信区间|四分位距)\s*[:：=]?\s*$", re.I)
INDEX = re.compile(r"(?:\b(?:values?|arr(?:ay)?|matrix|data|list|vec(?:tor)?|idx)|\b[a-z]|_[a-z_0-9]+)$", re.I)
INDEX_CONTEXT = re.compile(
    r"(?:\b(?:array|subscript|index(?:ing)?|element|access|code|python|numpy|vector|matrix|tensor)"
    r"|数组|下标|索引|矩阵|代码)[^.!?。！？;\n\x00]{0,36}$", re.I,
)
PROSE_MODIFIER = re.compile(
    r"\b(?:publish(?:ed)?|previous(?:ly)?|original|experimental|reported|existing|available|"
    r"observed|reference|literature|survey|clinical|empirical|prior|public|measured)\s+$", re.I,
)


def index_usage(leading, trailing, raised):
    """Distinguish an explicit subscript from an ambiguous noun in running text."""
    match = INDEX.search(leading)
    if not match:
        return ""
    prefix = leading[:match.start()]
    if (INDEX_CONTEXT.search(prefix) or re.search(r"(?:[=+\-*/(]|->)\s*$|\w\.$", prefix)
            or re.match(r"\s*(?:\[|[=+*/]|[!<>]=|\.([a-zA-Z_])|\+=|-=)", trailing)):
        return "index"
    word = match.group().casefold()
    if word in {"data", "value", "values", "list", "matrix", "vector", "array"}:
        if word == "data" or raised or PROSE_MODIFIER.search(prefix):
            return "possible_index"
    return "index"


POWER = re.compile(r"(?:[0-9０-９=+×^/−-]|\b(?:[a-z]|[nµμmck]?m|mol|kg|mg|ml|sec|min|hr|day|Ca|Fe|Na|CO))$", re.I)
EXCLUDED = {W + name for name in (
    "del", "moveFrom", "txbxContent", "fldSimple", "drawing", "pict", "object",
    "footnoteReference", "endnoteReference", "tab", "br", "cr", "sym", "delText",
)}
INVISIBLE = {W + name for name in ("pPr", "rPr", "instrText", "fldData")}


def value(node, path):
    child = node.find(path)
    return child.get(W + "val") if child is not None else None


def style_lookup(styles):
    """Resolve only vertical alignment. A local baseline cancels inherited superscript."""
    tree = ET.fromstring(styles) if styles else ET.Element(W + "styles")
    nodes = {s.get(W + "styleId"): s for s in tree.findall(W + "style")}
    defaults = {s.get(W + "type"): key for key, s in nodes.items()
                if s.get(W + "default") in {"1", "true", "on"}}
    cache = {}

    def lookup(key):
        if key in cache:
            return cache[key]
        current, seen = key, set()
        while current and current in nodes and current not in seen:
            seen.add(current)
            style = nodes[current]
            alignment = value(style, W + "rPr/" + W + "vertAlign")
            if alignment:
                cache[key] = alignment
                return alignment
            current = value(style, W + "basedOn")
        cache[key] = None
        return None

    def raised(run, paragraph_style):
        direct = value(run, W + "rPr/" + W + "vertAlign")
        character = value(run, W + "rPr/" + W + "rStyle") or defaults.get("character")
        for source, alignment in (("direct", direct), ("character_style", lookup(character)),
                                  ("paragraph_style", lookup(paragraph_style or defaults.get("paragraph")))):
            if alignment:
                return source if alignment == "superscript" else ""
        return ""

    return raised


def outside_text(body, raised):
    """Emit one paragraph at a time. Keep complex-field depth across paragraphs."""
    depth = 0
    table_count = 0
    indexes = {p: i for i, p in enumerate(body.iter(W + "p"), 1)}

    def blocks(node, cell=None, revision=False):
        nonlocal table_count
        if node.tag in EXCLUDED:
            return
        revision = revision or node.tag in {W + "ins", W + "moveTo"}
        if node.tag == W + "p":
            yield node, cell, revision
        elif node.tag == W + "tbl":
            table_count += 1
            number = table_count
            for i, row in enumerate(node.findall(W + "tr"), 1):
                for j, col in enumerate(row.findall(W + "tc"), 1):
                    yield from blocks(col, {"table": number, "row": i, "cell": j}, revision)
        else:
            for child in node:
                yield from blocks(child, cell, revision)

    for paragraph, cell, revised in blocks(body):
        pstyle = value(paragraph, W + "pPr/" + W + "pStyle")
        chunks, alignments, revisions = [], [], []

        def visit(node, alignment="", revision=False):
            nonlocal depth
            if node.tag in INVISIBLE:
                return
            if node.tag == W + "fldChar":
                kind = node.get(W + "fldCharType")
                if kind == "begin":
                    depth += 1
                elif kind == "end":
                    depth = max(0, depth - 1)
                text = "\0"
            elif node.tag in EXCLUDED:
                text = "\0"
            elif node.tag == W + "t":
                if depth:
                    return
                text = node.text or ""
            else:
                if node.tag == W + "r":
                    alignment = raised(node, pstyle)
                revision = revision or node.tag in {W + "ins", W + "moveTo"}
                for child in node:
                    visit(child, alignment, revision)
                return
            chunks.append(text)
            alignments.extend([alignment if text != "\0" else ""] * len(text))
            revisions.extend([revision] * len(text))

        visit(paragraph, revision=revised)
        yield ({"paragraph": indexes[paragraph], **(cell or {})},
               "".join(chunks), alignments, revisions)


def trailing_unit(leading, trailing):
    """Return a matched physical unit for a bracketed interval, or empty string."""
    if CITATION_CUE.search(leading):
        return ""
    snippet = trailing.lstrip(" \t\u00a0")
    if not snippet:
        return ""
    matched = TRAILING_UNIT_UNAMBIGUOUS.match(snippet)
    if matched:
        return matched.group(0)
    if INTERVAL_CUE.search(leading):
        matched = TRAILING_UNIT_WITH_CUE.match(snippet)
        if matched:
            return matched.group(0)
    return ""


def markers(text, alignments, temporary):
    """Mask known groups before scanning raised digits. Never expand ranges."""
    mask = list(text)
    index_end = None
    for kind, pattern in (("temporary", temporary), ("bracket", BRACKETS)):
        for match in pattern.finditer("".join(mask)):
            start, end = match.span()
            mask[start:end] = ["\0"] * (end - start)
            leading = text[max(0, start - 80):start]
            if kind == "bracket":
                usage = index_usage(leading, text[end:end + 36], any(alignments[start:end]))
                if usage == "index" or index_end == start:
                    index_end = end
                    continue
                if INTERVAL.search(leading):
                    continue
                if PAIR_INTERVAL_SEPARATORS.search(text[start:end]):
                    unit = trailing_unit(leading, text[end:end + 32])
                    if unit:
                        yield start, end, "dimensional_interval", unit
                        continue
                if usage == "possible_index":
                    yield start, end, "ambiguous_bracket", ""
                    continue
            yield start, end, kind, ""
    styled = "".join(ch if alignments[i] else "\0" for i, ch in enumerate(mask))
    for kind, pattern, source in (("superscript", RAISED, styled),
                                  ("unicode_superscript", UNICODE_RAISED, "".join(mask))):
        for match in pattern.finditer(source):
            start, end = match.span()
            leading = text[max(0, start - 80):start].rstrip()
            if not leading or POWER.search(leading) or INTERVAL.search(leading):
                continue
            yield start, end, kind, ""


def review(members, fields, temporary, headings):
    body = ET.fromstring(members["word/document.xml"]).find(W + "body")
    if body is None or not fields.get("balanced_field_stack"):
        return {"status": "UNVERIFIED", "reason": "Missing Word body or unbalanced fields"}
    locations, candidates, pending, low_confidence = {}, [], [], []
    bibliography = False
    skipped = 0
    raised = style_lookup(members.get("word/styles.xml"))
    for location, text, alignments, revisions in outside_text(body, raised):
        locations[location["paragraph"]] = location
        normalized = text.replace("\0", "").strip().rstrip(":：").casefold()
        if normalized in headings and "table" not in location:
            bibliography = True
            continue
        if bibliography and normalized:
            if BRACKETS.match(normalized) and "table" not in location and not temporary.search(text):
                skipped += 1
                continue
            bibliography = False
        for start, end, kind, unit in sorted(markers(text, alignments, temporary)):
            row = {**location, "marker": text[start:end], "kind": kind,
                   "context": text[max(0, start - 36):min(len(text), end + 36)].replace("\0", "…"),
                   "tracked_insertion": any(revisions[start:end]),
                   "format_sources": sorted(set(alignments[start:end]) - {""})}
            if kind == "ambiguous_bracket":
                row.update(kind="bracket", ambiguity="citation_or_index")
            if kind == "temporary":
                pending.append(row)
            elif kind == "dimensional_interval":
                row["confidence"] = "low"
                row["unit"] = unit
                row["occurrence"] = len(low_confidence) + 1
                low_confidence.append(row)
            else:
                row["occurrence"] = len(candidates) + 1
                candidates.append(row)

    live = []
    for field in fields["all_fields"]:
        if not field["code"].startswith("ADDIN EN.CITE") or field["code"].startswith("ADDIN EN.CITE.DATA"):
            continue
        index = field["begin_paragraph"]
        live.append({**locations.get(index, {"paragraph": index, "outside_scan": True}),
                     "field_index": len(live) + 1, "display": field["result"],
                     "metadata_valid": field["has_endnote_xml"],
                     "records": [{k: row[k] for k in ("library_ids", "original_id", "title",
                                                       "year", "first_author_family", "doi", "accession_number")}
                                 for row in field["embedded_records"]]})
    notes = fields.get("notes_temporary_citations_remaining", 0)
    temp_count = fields.get("temporary_citations_remaining", 0)
    needs_review = (candidates or pending or notes or temp_count or
                    any(not row["metadata_valid"] for row in live))
    summary_zh = (f"EndNote 主引文域 {len(live)} 处，域外疑似编号 {len(candidates)} 处，"
                  f"域外临时引文 {len(pending)} 处，脚注和尾注临时标记 {notes} 处。")
    if low_confidence:
        summary_zh += f"（另单列带量纲区间低置信度提示 {len(low_confidence)} 处）"
    return {
        "status": "REVIEW" if needs_review else "NO_CANDIDATES",
        "summary_zh": summary_zh,
        "scope": "Visible main body and ordinary table cells. One-based XML paragraphs and physical cells.",
        "unverified": ["notes numbering", "headers/footers", "text boxes", "equations",
                       "author-date text", "claim support", "native refresh"],
        "guidance": {
            "candidates": "Confirm the paper or mark as ordinary text. Never use a display number as a record ID.",
            "low_confidence_candidates": "Bracketed numeric intervals followed by physical units; verify they are measurements rather than citations.",
            "temporary": "Confirm the target library and refresh a copy using the official Word add-in.",
            "live": "Check embedded metadata against a frozen library before relying on a record number.",
        },
        "skipped_numbered_bibliography_rows": skipped, "notes_temporary": notes,
        "live": live, "candidates": candidates, "low_confidence_candidates": low_confidence,
        "temporary": pending,
    }


def compare_reviews(before, after):
    """Pair only unique, exact embedded groups. Repeated citations remain separate."""
    if any(item["status"] == "UNVERIFIED" for item in (before, after)):
        return {"status": "UNVERIFIED", "reason": "Both inventories are required"}

    def groups(rows):
        by_identity = {}
        for row in rows:
            identity = None
            if row["metadata_valid"] and row["records"] and all(
                    len(record["library_ids"]) == 1 for record in row["records"]):
                identity = tuple((tuple(r["library_ids"]), r["original_id"], r["title"], r["year"],
                                  r["first_author_family"], r["doi"], r["accession_number"])
                                 for r in row["records"])
            by_identity.setdefault(identity, []).append(row)
        return by_identity

    old, new = groups(before["live"]), groups(after["live"])
    pairs, unpaired = [], []
    for key in dict.fromkeys([*old, *new]):
        left, right = old.get(key, []), new.get(key, [])
        if key is not None and len(left) == len(right) == 1:
            pairs.append({"before": left[0], "after_field_index": right[0]["field_index"],
                          "after_display": right[0]["display"],
                          "display_changed": left[0]["display"] != right[0]["display"]})
        else:
            unpaired.append({"before": left, "after_field_indexes": [r["field_index"] for r in right]})
    return {"status": "REVIEW" if unpaired else "COMPARED",
            "scope": "Unique exact embedded groups only. No inferred rebindings.",
            "pairs": pairs, "unpaired": unpaired, "previous_candidates": before["candidates"],
            "previous_low_confidence": before.get("low_confidence_candidates", []),
            "previous_temporary": before["temporary"]}
