"""Import the plugin's frozen Journal Article delta into an isolated Mac candidate."""
from __future__ import annotations

from pathlib import Path
import re
import secrets
import shutil
import tempfile
from urllib.parse import urlsplit
from urllib.request import url2pathname
from xml.etree import ElementTree as ET

from macos_cwyw import Library, apple
from native_session import digest, event
from _common import require_closed_pair

_CREATE = """
on run argv
 set expectedPath to item 1 of argv
 set xmlRec to read (POSIX file (item 2 of argv) as alias) as «class utf8»
 set expectedCount to (item 3 of argv) as integer
 if application id "com.ThomsonResearchSoft.EndNote" is not running then error "EndNote exited"
 tell application id "com.ThomsonResearchSoft.EndNote"
  if (count documents) is not 1 then error "Unexpected EndNote library count"
  considering case
   if (POSIX path of (file of document 1 as alias)) is not expectedPath then error "Library changed"
  end considering
  if (count (retrieve "all" records in document 1)) is not expectedCount then error "Record count changed"
  create record in document 1 with xmlRec
  return count (retrieve "all" records in document 1)
 end tell
end run
"""


def _records(delta: bytes):
    """Only decode the two ENW emitters in this package. Never drop unknown fields."""
    text = delta.decode("utf-8").replace("\r\n", "\n")
    if not text.endswith("\n\n"):
        raise ValueError("Incomplete EndNote delta")
    for block in text[:-2].split("\n\n"):
        fields = {}
        authors = []
        for line in block.split("\n"):
            match = re.fullmatch(r"%([0ATJDVNPRMX>]) ([^\x00-\x1f]+)", line)
            if not match:
                raise ValueError("Unsupported ENW tag or invalid field")
            key, value = match.groups()
            if key == "A":
                authors.append(value)
            elif key in fields:
                raise ValueError(f"Repeated ENW field %{key}")
            else:
                fields[key] = value
        if fields.get("0") != "Journal Article" or not authors or not fields.get("T") or not fields.get("D"):
            raise ValueError("Expected journal article with authors, title and year")
        record = ET.Element("record")
        ET.SubElement(record, "ref-type", name="Journal Article").text = "17"
        people = ET.SubElement(ET.SubElement(record, "contributors"), "authors")
        for author in authors:
            ET.SubElement(people, "author").text = author
        titles = ET.SubElement(record, "titles")
        ET.SubElement(titles, "title").text = fields["T"]
        if "J" in fields:
            ET.SubElement(titles, "secondary-title").text = fields["J"]
            ET.SubElement(ET.SubElement(record, "periodical"), "full-title").text = fields["J"]
        ET.SubElement(ET.SubElement(record, "dates"), "year").text = fields["D"]
        for tag, name in (("V", "volume"), ("N", "number"), ("P", "pages"), ("M", "accession-num"),
                          ("X", "abstract"), ("R", "electronic-resource-num")):
            if tag in fields:
                ET.SubElement(record, name).text = fields[tag]
        path = None
        if ">" in fields:
            url = urlsplit(fields[">"])
            path = Path(url2pathname(url.path))
            if (url.scheme != "file" or url.netloc or not path.is_absolute() or path.suffix.lower() != ".pdf"
                    or not path.is_file() or path.resolve().as_uri() != fields[">"]):
                raise ValueError("Expected one regular local PDF")
        yield record, path


def _stage_pdf(candidate, record, path):
    # create record treats file: as a link to the source Mac. Keep the bytes in
    # the *new copy* and ask EndNote itself to create the internal attachment.
    data = candidate.with_suffix(".Data")
    pdf = data / "PDF"
    if data.is_symlink() or pdf.is_symlink() or not data.is_dir():
        raise ValueError("Unsafe candidate PDF directory")
    pdf.mkdir(exist_ok=True)
    folder = pdf / str(1_000_000_000 + secrets.randbelow(1_000_000_000))
    folder.mkdir()
    dest = folder / "article.pdf"
    with path.open("rb") as source, dest.open("xb") as out:
        shutil.copyfileobj(source, out)
    if digest(path) != digest(dest):
        raise RuntimeError("Attachment changed during copy")
    urls = ET.SubElement(ET.SubElement(record, "urls"), "pdf-urls")
    ET.SubElement(urls, "url").text = "internal-pdf://" + dest.relative_to(pdf).as_posix()


def import_mac(enl_path, enw_path, timeout, frozen_delta):
    if not frozen_delta or enw_path.read_bytes() != frozen_delta:
        raise ValueError("Mac import requires the original frozen delta")
    batch = list(_records(frozen_delta))
    library = Library(enl_path, timeout)
    if not re.search(r"-CWYW-[0-9a-f]{10}\.enl$", library.path.name):
        raise ValueError("Only newly generated library candidates support native import")
    require_closed_pair(library.path)
    for root, path in batch:
        if path:
            _stage_pdf(library.path, root, path)
    with tempfile.TemporaryDirectory(dir=enw_path.parent, prefix="mac-import-") as directory:
        count = library.open()
        for index, (root, _) in enumerate(batch, 1):
            record = Path(directory) / f"record-{index}.xml"
            record.write_bytes(ET.tostring(root, encoding="utf-8"))
            library.window("check")
            event("import_record", current=index, total=len(batch))
            observed = int(apple(_CREATE, library.path, record, count, timeout=timeout))
            library.check()
            if observed != count + 1:
                raise RuntimeError("Unexpected EndNote record count after create. Inspect the candidate.")
            count = observed
        library.close()
    return {"cleanly_closed": True, "main_pid": library.pid, "method": "macOS_create_record",
            "created": len(batch), "active_count": count}
