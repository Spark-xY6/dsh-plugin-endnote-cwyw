"""Resolve explicitly requested reference lists without downloading article full text.

Collect writes metadata and provenance; plan is read-only; import-candidate uses
EndNote's existing native importer on a separate library. Never publishes a master.
"""
from __future__ import annotations

import argparse
import copy
from datetime import datetime, timezone
import hashlib
import html
import json
from pathlib import Path
import re
import shutil
import sys
import time
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlencode
from urllib.request import ProxyHandler, Request, build_opener
from uuid import uuid4

from lxml import etree

import library_registry as registry
from _common import check_work_path, normalize_author_family, normalize_doi, normalize_title
from reference_identity import IdentityReview, RecordIndex
from sync_to_endnote import plan_import, sync_candidate, tree_digest

SCHEMA = "endnote-bibliography-batch/1"
TOOL = "endnote_cwyw"
EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/"
CROSSREF = "https://api.crossref.org/works"
MAX_BYTES = 8 * 1024 * 1024


class Review(ValueError):
    """A person must resolve identity or unsupported metadata before import."""


class RetrievalError(RuntimeError):
    pass


def clean(value):
    return " ".join(str(value or "").split())


def now():
    return datetime.now(timezone.utc).isoformat()


def work_path(path):
    result = check_work_path(Path(path))
    if result.is_relative_to(Path(__file__).resolve().parents[3]) or any(
        p.casefold() in {"scripts", "src", "codings", "bin"} for p in result.parts
    ):
        raise ValueError("Keep metadata, caches and receipts outside the plugin/skill code")
    return result


def seal(value):
    value = dict(value)
    value["receipt_sha256"] = registry.signature(value)
    return value


def verify_seal(value):
    payload = {k: v for k, v in value.items() if k != "receipt_sha256"}
    if value.get("receipt_sha256") != registry.signature(payload):
        raise ValueError("Receipt changed; regenerate from the original input")


def nbib_authors(pairs):
    authors, families, pending_full = [], [], False
    for tag, value in pairs:
        value = clean(value)
        if tag == "FAU":
            authors.append(value)
            families.append(value.split(",", 1)[0])
            pending_full = True
        elif tag == "AU":
            short = re.fullmatch(r"(.+?)\s+([A-Z]{1,8})(?:\s+(Jr|Sr|II|III|IV))?", value)
            family = short[1] if short else value
            if pending_full:
                if normalize_author_family(family) != normalize_author_family(families[-1]):
                    raise Review("FAU/AU author pair disagrees; review the original NBIB")
            else:
                authors.append(family + ", " + short[2] + (", " + short[3] if short[3] else "") if short else value)
                families.append(family)
            pending_full = False
        elif tag == "CN":
            authors.append(value if "," in value else value + ",")
            families.append(value.rstrip(","))
            pending_full = False
    return authors, families[0] if families else ""


def parse_nbib(raw):
    """Keep every original MEDLINE record, continuation, author order and tag."""
    raw = raw.lstrip("\ufeff")
    chunks = re.split(r"(?m)(?=^PMID\s*-)" , raw)
    if chunks[0].strip():
        raise Review("NBIB must start with a PMID field, not HTML or another format")
    result = []
    for chunk in chunks[1:]:
        pairs = []
        for line in chunk.splitlines():
            if not line.strip():
                continue
            field = re.match(r"^([A-Z0-9]{2,4})\s*-\s?(.*)$", line)
            if field:
                pairs.append([field[1], field[2]])
            elif line.startswith("      ") and pairs:
                pairs[-1][1] += " " + line.strip()
            else:
                raise Review("Malformed NBIB field/continuation; input was not silently skipped")
        tags = {}
        for key, value in pairs:
            tags.setdefault(key, []).append(clean(value))
        first = lambda tag: tags.get(tag, [""])[0]
        dois = {normalize_doi(v[:-6].strip()) for tag in ("LID", "AID")
                for v in tags.get(tag, []) if v.lower().endswith(" [doi]")}
        dois.discard("")
        if len(dois) > 1:
            raise Review("One NBIB record contains conflicting DOIs")
        authors, family = nbib_authors(pairs)
        date = first("DP") or first("DEP")
        year = re.search(r"\b((?:18|19|20)\d{2})", date)
        types = tags.get("PT", [])
        result.append({"pmid": first("PMID"), "doi": next(iter(dois), ""), "title": first("TI"),
                       "authors": authors, "first_author_family": family,
                       "year": year[1] if year else "", "journal": first("JT") or first("TA"),
                       "journal_abbreviation": first("TA"), "volume": first("VI"), "issue": first("IP"),
                       "pages": first("PG"), "abstract": " ".join(tags.get("AB", [])),
                       "publication_types": types, "reference_type": "Journal Article",
                       "is_retracted": any("retract" in t.casefold() for t in types),
                       "unsupported_type": any(t.casefold() in {"book", "book chapter", "preprint"} for t in types),
                       "_nbib": chunk.strip() + "\n\n"})
    if not result:
        raise Review("No PubMed records in NBIB")
    return result


def from_crossref(message):
    def first(key):
        values = message.get(key) or []
        return clean(html.unescape(re.sub(r"<[^>]*>", "", str(values[0])))) if isinstance(values, list) and values else ""
    authors = []
    for person in message.get("author") or []:
        if person.get("family"):
            authors.append(clean(person["family"]) + (", " + clean(person["given"]) if person.get("given") else ""))
        elif person.get("name"):
            authors.append(clean(person["name"]) + ",")
    date = next((message[k].get("date-parts", [[]])[0] for k in
                 ("published-print", "published-online", "published", "issued")
                 if message.get(k, {}).get("date-parts")), [])
    return {"doi": normalize_doi(message.get("DOI")), "pmid": "", "title": first("title"),
            "authors": authors, "first_author_family": authors[0].split(",", 1)[0] if authors else "",
            "year": str(date[0]) if date else "", "journal": first("container-title"),
            "volume": clean(message.get("volume")), "issue": clean(message.get("issue")),
            "pages": clean(message.get("page") or message.get("article-number")),
            "abstract": clean(html.unescape(re.sub(r"<[^>]*>", " ", message.get("abstract") or ""))),
            "reference_type": "Journal Article", "publication_types": [message.get("type", "")],
            "unsupported_type": message.get("type") != "journal-article",
            "identity_review": "Crossref update/retraction relationship requires review" if any(
                x.get("type") in {"retraction", "withdrawal"} for x in message.get("update-to", [])
            ) else ""}


def enrich_pubmed_xml(records, raw):
    """MEDLINE text may transliterate accents; preserve Unicode from NCBI XML."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    root = etree.fromstring(raw.encode("utf-8"), parser)
    by_id = {r["pmid"]: copy.deepcopy(r) for r in records}
    seen = set()
    for article in root.findall("./PubmedArticle"):
        pmid = clean(article.findtext("./MedlineCitation/PMID"))
        if pmid not in by_id or pmid in seen:
            raise Review("PubMed XML identity/count differs from MEDLINE")
        seen.add(pmid)
        target = by_id[pmid]
        body = article.find("./MedlineCitation/Article")
        if body is None:
            raise Review("PubMed XML lacks a journal article")
        title_node = body.find("ArticleTitle")
        title = clean("".join(title_node.itertext())) if title_node is not None else ""
        if normalize_title(title) != normalize_title(target["title"]):
            raise Review("PubMed XML and MEDLINE titles disagree")
        doi_nodes = article.findall('./PubmedData/ArticleIdList/ArticleId[@IdType="doi"]') + body.findall('./ELocationID[@EIdType="doi"]')
        dois = {normalize_doi(n.text) for n in doi_nodes if n.text}
        if len(dois) > 1 or (target["doi"] and dois and target["doi"] not in dois):
            raise Review("PubMed XML and MEDLINE DOI identities disagree")
        authors, families = [], []
        author_list = body.find("AuthorList")
        if author_list is not None and author_list.get("CompleteYN", "Y") != "Y":
            raise Review("PubMed explicitly marks the author list incomplete")
        for author in body.findall("./AuthorList/Author"):
            collective = clean(author.findtext("CollectiveName"))
            family = collective or clean(author.findtext("LastName"))
            given = clean(author.findtext("ForeName") or author.findtext("Initials"))
            suffix = clean(author.findtext("Suffix"))
            if not family:
                raise Review("PubMed XML contains an unnamed author")
            authors.append(family + ("," if collective else ", " + given if given else "") + (", " + suffix if suffix else ""))
            families.append(family)
        if len(authors) != len(target["authors"]) or any(
            normalize_title(a) != normalize_title(b) for a, b in zip(authors, target["authors"])
        ):
            raise Review("PubMed XML/MEDLINE author lists disagree beyond character transliteration")
        abstract_parts = []
        for node in body.findall("./Abstract/AbstractText"):
            content = clean("".join(node.itertext()))
            label = clean(node.get("Label"))
            if content:
                abstract_parts.append((label + ": " if label else "") + content)
        if target.get("abstract") and not abstract_parts:
            raise Review("PubMed XML lacks the existing MEDLINE abstract; no silent metadata downgrade")
        if target.get("abstract") and normalize_title(target["abstract"]).replace(" ", "") != normalize_title(" ".join(abstract_parts)).replace(" ", ""):
            raise Review("PubMed XML/MEDLINE abstract versions differ; review both original sources")
        target.update(title=title, authors=authors, first_author_family=families[0] if families else "",
                      abstract=" ".join(abstract_parts), metadata_basis="PubMed XML; original MEDLINE retained in _nbib")
        if dois:
            target["doi"] = next(iter(dois))
    if seen != set(by_id):
        raise Review("PubMed XML did not cover every requested MEDLINE record")
    return [by_id[r["pmid"]] for r in records]


def validate_record(record):
    if record.get("unsupported_type"):
        raise Review("Native batch route currently supports journal articles; review this publication type")
    if record.get("is_retracted") or record.get("identity_review"):
        raise Review(record.get("identity_review") or "Retraction flag requires explicit review")
    if not record.get("title") or not record.get("authors") or not record.get("first_author_family") or not record.get("journal"):
        raise Review("Missing title, author or journal; do not invent bibliographic fields")
    if not re.fullmatch(r"(?:18|19|20)\d{2}", str(record.get("year", ""))):
        raise Review("Missing or unsupported publication year")
    if record.get("pmid") and not re.fullmatch(r"[1-9]\d{0,9}", str(record["pmid"])):
        raise Review("Malformed PMID")
    if record.get("doi") and not re.fullmatch(r"10\.\d{4,9}/\S+", record["doi"]):
        raise Review("Malformed DOI")


def parse_spec(value):
    if isinstance(value, str):
        value = clean(value)
        pmid = re.fullmatch(r"(?:PMID\s*:\s*)?([1-9]\d{0,9})", value, re.I)
        if pmid:
            value = {"pmid": pmid[1]}
        elif re.match(r"^(?:https?://(?:dx\.)?doi\.org/|doi\s*:|10\.)", value, re.I):
            value = {"doi": value}
        else:
            value = {"title": value}
    if not isinstance(value, dict) or set(value) - {"pmid", "doi", "title", "year", "first_author_family"}:
        raise Review("Use a title, DOI, PMID, or an object with bibliographic identity fields")
    spec = {k: clean(v) for k, v in value.items() if v is not None}
    if spec.get("doi"):
        spec["doi"] = normalize_doi(spec["doi"])
        if not re.fullmatch(r"10\.\d{4,9}/\S+", spec["doi"]):
            raise Review("Invalid DOI input")
    if spec.get("pmid") and not re.fullmatch(r"[1-9]\d{0,9}", spec["pmid"]):
        raise Review("Invalid PMID input")
    if not any(spec.get(k) for k in ("pmid", "doi", "title")):
        raise Review("Empty identity input")
    return spec


def matches(spec, record):
    for key in ("pmid", "doi", "year"):
        if spec.get(key) and spec[key] != record.get(key):
            return False
    if spec.get("title") and normalize_title(spec["title"]) != normalize_title(record.get("title")):
        return False
    if spec.get("first_author_family") and normalize_author_family(spec["first_author_family"]) != normalize_author_family(record.get("first_author_family")):
        return False
    return True


class MetadataClient:
    """Bounded downloads, persistent response cache, direct connection by default."""
    def __init__(self, cache, *, offline=False, refresh=False, proxy_fallback=False, email=""):
        self.cache = work_path(cache)
        self.cache.mkdir(parents=True, exist_ok=True)
        self.offline, self.refresh, self.proxy_fallback = offline, refresh, proxy_fallback
        self.email, self.last, self.events = email, 0.0, []

    def get(self, url):
        key = hashlib.sha256(url.encode("utf-8")).hexdigest()
        path = self.cache / (key + ".json")
        if path.exists() and not self.refresh:
            value = json.loads(path.read_text(encoding="utf-8"))
            verify_seal(value)
            if value["url"] != url or value["body_sha256"] != hashlib.sha256(value["body"].encode()).hexdigest():
                raise ValueError("Cache URL/body checksum mismatch")
            self.events.append({"url": url, "status": "CACHE", "retrieved_at": value["retrieved_at"]})
            return value["body"], {k: value[k] for k in ("url", "body_sha256", "retrieved_at", "transport")}
        if self.offline:
            raise RetrievalError("Offline cache miss: " + url)
        failure = None
        for proxy in ([False, True] if self.proxy_fallback else [False]):
            if proxy:
                print("Direct metadata request failed; retrying with the current proxy environment preserved", file=sys.stderr)
            opener = build_opener(ProxyHandler() if proxy else ProxyHandler({}))
            for attempt in range(2):
                time.sleep(max(0, .4 - (time.monotonic() - self.last)))
                self.last = time.monotonic()
                try:
                    request = Request(url, headers={"User-Agent": "endnote-cwyw/0.5.0 (bibliographic metadata)"})
                    with opener.open(request, timeout=20) as response:
                        payload = response.read(MAX_BYTES + 1)
                    if len(payload) > MAX_BYTES:
                        raise RetrievalError("Metadata response exceeds 8 MiB")
                    body = payload.decode("utf-8-sig")
                    value = seal({"url": url, "body": body, "body_sha256": hashlib.sha256(body.encode()).hexdigest(),
                                  "retrieved_at": now(), "transport": "proxy_environment" if proxy else "direct"})
                    if path.exists():
                        archive = self.cache / "history" / (key + "-" + uuid4().hex + ".json")
                        archive.parent.mkdir(exist_ok=True)
                        shutil.copy2(path, archive)
                    registry.write_json(path, value, replace=True)
                    self.events.append({"url": url, "status": "FETCHED", "transport": value["transport"]})
                    return body, {k: value[k] for k in ("url", "body_sha256", "retrieved_at", "transport")}
                except HTTPError as exc:
                    failure = f"HTTP {exc.code}"
                    self.events.append({"url": url, "status": failure, "attempt": attempt + 1})
                    if exc.code not in {429, 500, 502, 503, 504}:
                        raise RetrievalError(f"{failure}: {url}") from exc
                    time.sleep(2 * (attempt + 1))
                except (URLError, TimeoutError, OSError) as exc:
                    failure = str(exc)
                    self.events.append({"url": url, "status": failure, "attempt": attempt + 1})
        raise RetrievalError(f"Metadata request failed: {url}: {failure}")

    def pubmed(self, route, **params):
        params.update(db="pubmed", tool=TOOL)
        if self.email:
            params["email"] = self.email
        return self.get(EUTILS + route + "?" + urlencode(params))

    def records(self, pmids):
        raw, receipt = self.pubmed("efetch.fcgi", id=",".join(pmids), rettype="medline", retmode="text")
        records = parse_nbib(raw)
        if {r["pmid"] for r in records} != set(pmids) or len(records) != len(set(pmids)):
            raise Review("EFetch did not return exactly the requested PMIDs")
        xml, xml_receipt = self.pubmed("efetch.fcgi", id=",".join(pmids), retmode="xml")
        try:
            records = enrich_pubmed_xml(records, xml)
        except etree.XMLSyntaxError as exc:
            raise Review("Invalid PubMed XML metadata") from exc
        return records, {"provider": "PubMed EFetch", "medline": receipt, "unicode_xml": xml_receipt}

    def resolve(self, spec):
        sources = []
        if spec.get("pmid"):
            records, source = self.records([spec["pmid"]])
            sources.append(source)
        else:
            title_only = not spec.get("doi")
            if title_only and len(normalize_title(spec["title"]).replace(" ", "")) < 28 and not (
                spec.get("year") and spec.get("first_author_family")
            ):
                raise Review("Short/generic title needs DOI, PMID, or author and year")
            term = spec["doi"] + "[AID]" if not title_only else '"' + spec["title"].replace('"', '') + '"[Title]'
            records = []
            try:
                raw, source = self.pubmed("esearch.fcgi", term=term, retmode="json", retmax=20)
                sources.append(source)
                search = json.loads(raw)["esearchresult"]
                if int(search["count"]) > 20:
                    raise Review("PubMed query has more than 20 candidates; supply a stronger identifier")
                if search["idlist"]:
                    records, source = self.records(search["idlist"])
                    sources.append(source)
                records = [r for r in records if matches(spec, r)]
            except RetrievalError as exc:
                sources.append({"provider": "PubMed", "error": str(exc)})
            if not records:
                url = CROSSREF + ("/" + quote(spec["doi"], safe="") if not title_only else
                                  "?" + urlencode({"query.title": spec["title"], "rows": 20}))
                raw, source = self.get(url)
                sources.append(source)
                message = json.loads(raw)["message"]
                candidates = message["items"] if title_only else [message]
                records = [r for r in map(from_crossref, candidates) if matches(spec, r)]
                # A title may be absent from PubMed's phrase index but its DOI resolves.
                # Hydrate the confirmed DOI before combining providers; no recursive title query.
                if title_only and len(records) == 1 and records[0].get("doi"):
                    if records[0].get("identity_review") or records[0].get("unsupported_type") or records[0].get("is_retracted"):
                        raise Review("Crossref risk/type flag must be resolved before DOI hydration: " + str(records[0].get("identity_review") or records[0].get("publication_types")))
                    record, hydration_sources = self.resolve(dict(spec, doi=records[0]["doi"]))
                    return record, sources + hydration_sources
        if len(records) != 1 or not matches(spec, records[0]):
            raise Review(f"Expected one identity-verified record; found {len(records)}. Provide DOI/PMID or resolve candidates")
        validate_record(records[0])
        return records[0], sources


def format_enw(record):
    validate_record(record)
    lines = ["%0 Journal Article"]
    for author in record["authors"]:
        lines.append("%A " + clean(author))
    for field, tag in (("title", "T"), ("journal", "J"), ("year", "D"), ("volume", "V"),
                       ("issue", "N"), ("pages", "P"), ("doi", "R"), ("abstract", "X")):
        if record.get(field):
            lines.append("%" + tag + " " + clean(record[field]))
    if record.get("pmid"):
        lines.append("%M PMID: " + record["pmid"])
    return "\r\n".join(lines) + "\r\n\r\n"


def format_ris(record):
    validate_record(record)
    lines = ["TY  - JOUR"] + ["AU  - " + clean(a) for a in record["authors"]]
    for field, tag in (("title", "TI"), ("journal", "JO"), ("year", "PY"), ("volume", "VL"),
                       ("issue", "IS"), ("doi", "DO"), ("abstract", "AB")):
        if record.get(field):
            lines.append(tag + "  - " + clean(record[field]))
    if record.get("pages"):
        pages = re.split("[-–]", record["pages"], maxsplit=1)
        lines.append("SP  - " + clean(pages[0]))
        if len(pages) == 2:
            lines.append("EP  - " + clean(pages[1]))
    if record.get("pmid"):
        lines += ["AN  - PMID: " + record["pmid"], "UR  - https://pubmed.ncbi.nlm.nih.gov/" + record["pmid"] + "/"]
    return "\r\n".join(lines + ["ER  - ", "", ""])


METADATA_FIELDS = ("title", "authors", "doi", "pmid", "journal", "year", "volume", "issue", "pages", "abstract")


def metadata_value(key, value):
    if key == "authors":
        return tuple(normalize_title(a) for a in value or [])
    if key in {"title", "journal"}:
        return normalize_title(value)
    if key == "doi":
        return normalize_doi(value)
    if key == "pages":
        return clean(value).replace("–", "-")
    return clean(value)


def canonicalize(items):
    _, chosen, aliases = plan_import(items, {})
    chosen = copy.deepcopy(chosen)
    merged = []
    for item in items:
        canonical = chosen[aliases[item["pdf_id"]]]
        for key in METADATA_FIELDS:
            incoming, kept = metadata_value(key, item.get(key)), metadata_value(key, canonical.get(key))
            if incoming and kept and incoming != kept:
                raise IdentityReview(f"Duplicate metadata differs in {key}: {canonical['pdf_id']} / {item['pdf_id']}; resolve before import")
            if incoming and not kept:
                canonical[key] = copy.deepcopy(item[key])
                merged.append({"canonical_item": canonical["pdf_id"], "field": key, "from_item": item["pdf_id"]})
        if item.get("_nbib") and not canonical.get("_nbib"):
            canonical["_nbib"] = item["_nbib"]
    return chosen, aliases, merged


def verify_imported_metadata(expected, actual):
    observed = dict(actual)
    # Compare the complete native author list, not just the identity's first author.
    observed["authors"] = [s.strip() for s in str(actual["raw"].get("author", "")).replace("\r", "\n").splitlines() if s.strip()]
    for key in METADATA_FIELDS:
        wanted = metadata_value(key, expected.get(key))
        if wanted and wanted != metadata_value(key, observed.get(key)):
            raise RuntimeError(f"Native import changed or lost {key} for {expected['pdf_id']}; candidate requires review")


def collect(config, input_path, output_dir, client):
    input_path = Path(input_path).resolve(strict=True)
    output_dir = work_path(output_dir)
    raw = input_path.read_bytes()
    text = raw.decode("utf-8-sig")
    if input_path.suffix.casefold() == ".nbib":
        entries, local = parse_nbib(text), True
    else:
        entries = json.loads(text) if input_path.suffix.casefold() == ".json" else [r.strip() for r in text.splitlines() if r.strip()]
        local = False
    if not isinstance(entries, list) or not entries:
        raise ValueError("Expected a nonempty UTF-8 list, JSON array, or NBIB file")
    output_dir.mkdir(parents=True, exist_ok=False)
    source_name = "source-input" + input_path.suffix.lower()
    (output_dir / source_name).write_bytes(raw)
    rows, items = [], []
    for number, entry in enumerate(entries, 1):
        key = f"ref-{number:05d}"
        row = {"item_id": key, "input": entry if not local else {k: entry[k] for k in ("pmid", "doi", "title")}}
        try:
            if local:
                record = copy.deepcopy(entry)
                validate_record(record)
                sources = [{"provider": "supplied_nbib", "input_sha256": hashlib.sha256(raw).hexdigest()}]
            else:
                spec = parse_spec(entry)
                record, sources = client.resolve(spec)
                row["query"] = spec
            record["pdf_id"] = key  # existing identity planner's stable item key; no PDF is implied
            items.append(record)
            row.update(status="RESOLVED", sources=sources)
        except (Review, RetrievalError, KeyError, TypeError, json.JSONDecodeError) as exc:
            row.update(status="REVIEW", reason=str(exc))
        rows.append(row)
        print(f"Bibliographic records {number}/{len(entries)}: {row['status']}", file=sys.stderr)
    aliases, unique, merged, dedup_error = {}, {}, [], ""
    try:
        unique, aliases, merged = canonicalize(items)
    except IdentityReview as exc:
        dedup_error = str(exc)
    ready = all(row["status"] == "RESOLVED" for row in rows) and not dedup_error
    artifacts = {source_name: registry.digest(output_dir / source_name)}
    if ready:
        exports = {"references.enw": "".join(format_enw(r) for r in unique.values()),
                   "references.ris": "".join(format_ris(r) for r in unique.values())}
        nbib = "".join(r.get("_nbib", "") for r in unique.values())
        if nbib:
            exports["pubmed.nbib"] = nbib
        for name, value in exports.items():
            (output_dir / name).write_bytes(value.encode("utf-8"))
            artifacts[name] = registry.digest(output_dir / name)
    value = seal({"schema": SCHEMA, "batch_id": uuid4().hex, "created_at": now(),
                  "status": "READY" if ready else "REVIEW", "input_path": str(input_path),
                  "requested_count": len(entries), "resolved_count": len(items), "unique_count": len(unique),
                  "nbib_count": sum(bool(r.get("_nbib")) for r in unique.values()) if ready else 0,
                  "rows": rows, "items": items, "canonical_items": list(unique.values()),
                  "aliases": aliases, "merged_missing_fields": merged, "dedup_error": dedup_error,
                  "network_events": client.events, "artifacts": artifacts,
                  "fulltext_downloaded": False, "scientific_cards_authored": False})
    registry.write_json(output_dir / "manifest.json", value)
    registry.write_json(Path(config["index_dir"]) / "bibliography-history" / (value["batch_id"] + ".json"), value)
    return value


def read_manifest(path, *, return_sha256=False):
    path = Path(path).resolve(strict=True)
    raw = path.read_bytes()
    manifest_sha256 = hashlib.sha256(raw).hexdigest()
    value = json.loads(raw.decode("utf-8"))
    verify_seal(value)
    if value.get("schema") != SCHEMA or value.get("status") != "READY":
        raise ValueError("Resolve every requested record before importing this batch")
    if value["requested_count"] != len(value["items"]) or any(r["status"] != "RESOLVED" for r in value["rows"]):
        raise ValueError("Requested-item accounting mismatch")
    for name, digest in value["artifacts"].items():
        artifact = (path.parent / name).resolve(strict=True)
        if artifact.parent != path.parent or registry.digest(artifact) != digest:
            raise ValueError("Batch input/export artifact changed")
    for item in value["items"]:
        validate_record(item)
    canonical, aliases, merged = canonicalize(value["items"])
    if list(canonical.values()) != value["canonical_items"] or aliases != value["aliases"] or merged != value["merged_missing_fields"]:
        raise ValueError("Canonical metadata or duplicate accounting changed")
    references = path.parent / "references.enw"
    expected_export = "".join(format_enw(record) for record in value["canonical_items"]).encode("utf-8")
    if hashlib.sha256(expected_export).hexdigest() != registry.digest(references):
        raise ValueError("references.enw is not the current deterministic export of the sealed canonical items")
    return (value, manifest_sha256) if return_sha256 else value


def delta_enw_sha256(plan, batch):
    """Hash the exact missing-only import bytes in native planning order."""
    by_id = {item["pdf_id"]: item for item in batch["canonical_items"]}
    if set(by_id) != set(plan["input_to_canonical"].values()):
        raise ValueError("Canonical item IDs do not match the frozen input mapping")
    payload = "".join(format_enw(by_id[item_id]) for item_id in plan["pending_item_ids"]).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def verify_preserved_raw_records(before, after, new_record_ids):
    """Require every old active/Trash raw row to survive byte-for-byte as decoded values."""
    new_ids = {str(rid) for rid in new_record_ids}
    if after.get("library_id") != before.get("library_id"):
        raise RuntimeError("Native import changed the candidate library identity")
    if set(after.get("records", {})) - set(before.get("records", {})) != new_ids:
        raise RuntimeError("Native import created an unexpected active or Trash record set")
    for rid, row in before.get("records", {}).items():
        if rid not in after.get("records", {}) or after["records"][rid].get("raw") != row.get("raw"):
            raise RuntimeError(f"Native import changed or removed pre-existing raw record #{rid}")


def import_plan(config, manifest_path):
    batch, manifest_sha256 = read_manifest(manifest_path, return_sha256=True)
    state = registry.read_state(config)
    preferred, protection = registry.project_protection(config["_path"], config["canonical_enl"], config=config)
    active = {int(k): r for k, r in state["library"]["records"].items() if r["trash_state"] == 0}
    trash = {int(k): r for k, r in state["library"]["records"].items() if r["trash_state"] != 0}
    resolved, pending, aliases = plan_import(batch["canonical_items"], active, preferred, state["library"]["library_id"])
    for item in pending.values():
        if RecordIndex(trash).match(item) is not None:
            raise Review("A requested paper is already in Trash; review restoration before creating a new ID")
    return seal({"status": "PLANNED", "manifest_sha256": manifest_sha256,
                 "source": state["source"], "protected_hashes": protection,
                 "requested_count": batch["requested_count"], "existing": resolved,
                 "new_unique_count": len(pending), "pending_item_ids": list(pending), "aliases": aliases,
                 "input_to_canonical": batch["aliases"], "merged_missing_fields": batch["merged_missing_fields"],
                 "dedup_before": registry.plan_dedup(state), "native_import": "NOT_RUN"}), batch, preferred


def import_candidate(config, manifest_path, output_dir, *, expected_plan=None, import_timeout=40.0,
                     expected_data_tree_sha256=None, expected_delta_enw_sha256=None):
    plan, batch, preferred = import_plan(config, manifest_path)
    if expected_plan is not None and plan != expected_plan:
        raise ValueError("Import plan changed after queue submission; no candidate import started")
    source = Path(config["canonical_enl"])
    data_tree_sha256 = tree_digest(source.with_suffix(".Data"))
    actual_delta_enw_sha256 = delta_enw_sha256(plan, batch)
    if expected_data_tree_sha256 is not None and data_tree_sha256.casefold() != str(expected_data_tree_sha256).casefold():
        raise ValueError("Canonical .Data tree changed after queue submission; no candidate import started")
    if expected_delta_enw_sha256 is not None and actual_delta_enw_sha256.casefold() != str(expected_delta_enw_sha256).casefold():
        raise ValueError("Missing-only ENW plan changed after queue submission; no candidate import started")
    output_dir = work_path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=False)
    registry.write_json(output_dir / "plan-before.json", plan)
    work = output_dir / "audit"
    work.mkdir()
    result = sync_candidate(source, output_dir / "library", batch["canonical_items"], work, preferred,
                            expected_signature=(plan["source"]["enl_sha256"].upper(), plan["source"]["database_sha256"].upper()),
                            import_formatter=format_enw, import_timeout=import_timeout,
                            expected_data_tree_sha256=data_tree_sha256,
                            expected_delta_enw_sha256=actual_delta_enw_sha256)
    for path, digest in plan["protected_hashes"].items():
        if registry.digest(path) != digest:
            raise RuntimeError("A protected document or config changed during import; candidate not accepted")
    if registry.digest(manifest_path) != plan["manifest_sha256"]:
        raise RuntimeError("Batch changed during native import; candidate not accepted")
    if registry.closed_source(config) != plan["source"]:
        raise RuntimeError("Canonical library changed during final readback; candidate not accepted")
    manifest_file = Path(manifest_path).resolve()
    for name, wanted in batch["artifacts"].items():
        artifact = (manifest_file.parent / name).resolve(strict=True)
        if artifact.parent != manifest_file.parent or registry.digest(artifact).casefold() != wanted.casefold():
            raise RuntimeError(f"Batch artifact changed during native import: {name}")
    if tree_digest(source.with_suffix(".Data")).casefold() != data_tree_sha256.casefold():
        raise RuntimeError("Canonical .Data tree changed during native import; candidate not accepted")
    readback_path = (work / ("after.eni" if result["new_record_ids"] else "before.eni")).resolve()
    if Path(result.get("readback_snapshot_path", "")).resolve() != readback_path:
        raise RuntimeError("Native readback snapshot escaped the candidate audit directory")
    readback_sha256 = registry.digest(readback_path)
    candidate_enl = Path(result["enl_path"]).resolve(strict=True)
    candidate_database = candidate_enl.with_suffix(".Data") / "sdb/sdb.eni"
    if (result.get("readback_snapshot_sha256", "").casefold() != readback_sha256
            or result.get("candidate_database_sha256", "").casefold() != readback_sha256
            or registry.digest(candidate_database) != readback_sha256):
        raise RuntimeError("Live candidate database is not the snapshot that passed metadata readback")
    before_path = (work / "before.eni").resolve()
    if (registry.digest(before_path).casefold() != plan["source"]["database_sha256"].casefold()
            or result.get("before_snapshot_sha256", "").casefold() != plan["source"]["database_sha256"].casefold()
            or Path(result.get("before_snapshot_path", "")).resolve() != before_path):
        raise RuntimeError("Before snapshot is not the frozen canonical database baseline")
    if new_ids := set(result["new_record_ids"]):
        delta_path = (work / "delta_import.enw").resolve()
        if (registry.digest(delta_path).casefold() != actual_delta_enw_sha256.casefold()
                or result.get("delta_enw_sha256", "").casefold() != actual_delta_enw_sha256.casefold()
                or Path(result.get("delta_enw_path", "")).resolve() != delta_path):
            raise RuntimeError("Native delta ENW on disk is not the frozen import byte stream")
    before = registry.read_snapshot(before_path)
    after = registry.read_snapshot(readback_path)
    verify_preserved_raw_records(before, after, new_ids)
    for item in batch["canonical_items"]:
        rid = result["by_pdf_id"][item["pdf_id"]]["record_id"]
        if rid in result["new_record_ids"]:
            verify_imported_metadata(item, after["records"][str(rid)])
    state = copy.deepcopy(registry.read_state(config))
    state["library"] = after
    if registry.digest(candidate_database) != readback_sha256:
        raise RuntimeError("Candidate database changed before its receipt was sealed")
    value = seal({"status": "CANDIDATE_IMPORTED_REVIEW_REQUIRED", "plan": plan, "native_result": result,
                  "input_to_record_id": {key: result["by_pdf_id"][alias]["record_id"] for key, alias in batch["aliases"].items()},
                  "dedup_after": registry.plan_dedup(state), "master_published": False,
                  "native_reopen": "UNVERIFIED", "word_refresh": "NOT_RUN", "created_at": now()})
    registry.write_json(output_dir / "candidate-receipt.json", value)
    registry.write_json(Path(config["index_dir"]) / "bibliography-history" / (batch["batch_id"] + "-candidate-" + uuid4().hex + ".json"), value)
    return value


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=["collect", "plan-import", "import-candidate"])
    parser.add_argument("--project-config", type=Path, required=True)
    parser.add_argument("--input", type=Path)
    parser.add_argument("--manifest", type=Path)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--offline", action="store_true")
    parser.add_argument("--refresh", action="store_true")
    parser.add_argument("--proxy-fallback", action="store_true")
    parser.add_argument("--email", default="")
    args = parser.parse_args(argv)
    try:
        config = registry.load_config(args.project_config)
        with registry.locked(config["index_dir"]):
            if args.command == "collect":
                if not args.input or not args.output_dir:
                    parser.error("collect needs --input and a new --output-dir")
                client = MetadataClient(Path(config["index_dir"]) / "bibliography-cache", offline=args.offline,
                                        refresh=args.refresh, proxy_fallback=args.proxy_fallback, email=args.email)
                result = collect(config, args.input, args.output_dir, client)
            else:
                if not args.manifest:
                    parser.error("plan-import/import-candidate need --manifest")
                if args.command == "plan-import":
                    result, _, _ = import_plan(config, args.manifest)
                else:
                    if not args.output_dir:
                        parser.error("import-candidate needs a new --output-dir")
                    result = import_candidate(config, args.manifest, args.output_dir)
        if args.output:
            registry.write_json(work_path(args.output), result)
        print(json.dumps({k: result[k] for k in ("status", "requested_count", "resolved_count", "unique_count", "new_unique_count", "master_published") if k in result}, ensure_ascii=False))
        return 0 if result["status"] != "REVIEW" else 2
    except (ValueError, OSError, RuntimeError) as exc:
        print(json.dumps({"status": "REVIEW", "error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
