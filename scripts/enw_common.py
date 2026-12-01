"""File safety and parsing of EndNote metadata from existing Word fields."""
from __future__ import annotations

import base64
import hashlib
from html import unescape
import json
from pathlib import Path
import re
from zipfile import ZipFile

from lxml import etree


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MAIN = "word/document.xml"
TEMP = re.compile(r"\{[^{}\r\n]*[^\s{}\r\n][^{}\r\n]*\}")
YEAR = re.compile(r"(?:18|19|20|21)\d{2}[a-z]?", re.I)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def read_json(path):
    def unique(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f"Duplicate JSON key: {key}")
            result[key] = value
        return result
    return json.loads(data_path(path, ".json").read_text(encoding="utf-8-sig"), object_pairs_hook=unique)


def data_path(path, suffix):
    path = Path(path)
    resolved = path.resolve()
    if path.suffix.lower() != suffix or resolved.suffix.lower() != suffix:
        raise ValueError(f"Expected a {suffix} file: {path}")
    if any(part.casefold().endswith(".data") for part in (*path.parts, *resolved.parts)):
        raise ValueError("EndNote .Data paths are outside the permitted workflow")
    return path


def write_json(path, data):
    path = data_path(path, ".json")
    content = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8") + b"\n"
    with path.open("xb") as out:
        out.write(content)


def xml(data):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    root = etree.fromstring(data, parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTDs are unsupported")
    return root


def docx_bytes(path):
    return data_path(path, ".docx").read_bytes()


def cite_text(parent, path):
    node = parent.find(path)
    return "".join(node.itertext()).strip() if node is not None else ""


def parse_cites(data):
    """Decode inline or escaped EndNote XML. Preserve occurrences and order."""
    data = data.strip("\ufeff\x00 \r\n\t")
    if data.startswith("&lt;"):
        data = unescape(data)
    root = xml(data.encode("utf-8"))
    if root.tag != "EndNote":
        raise ValueError("Expected an EndNote payload")
    result = []
    for cite in root.findall("Cite"):
        record = cite.find("record")
        keys = cite.findall("record/foreign-keys/key[@app='EN']")
        ids = {k.get("db-id") for k in keys if k.get("db-id")}
        database = cite.find("record/database")
        library = next(iter(ids)) if len(ids) == 1 else None
        library_path = (database.get("path") or database.get("name")) if database is not None else None
        number = int(cite.findtext("RecNum") or "0")
        if number <= 0 or (record is not None and record.findtext("rec-number", str(number)) != str(number)):
            raise ValueError("Invalid or inconsistent EndNote record number")
        authors = ["".join(a.itertext()).strip() for a in cite.findall("record/contributors/authors/author")]
        if not all(a.strip() for a in authors):
            authors = []
        ref_type = cite.find("record/ref-type")
        result.append({
            "rec_num": number,
            "author": cite.findtext("Author", "").strip(),
            "authors": authors,
            "year": cite.findtext("Year", "").strip(),
            "title": cite_text(cite, "record/titles/title") or cite_text(cite, "title") or cite_text(cite, "Title"),
            "doi": (cite.findtext("record/electronic-resource-num") or cite.findtext("DOI") or cite.findtext("doi") or "").strip(),
            "journal": (cite.findtext("record/titles/secondary-title") or cite.findtext("SecondaryTitle") or "").strip(),
            "url": (cite.findtext("record/urls/web-urls/url") or cite.findtext("URL") or "").strip(),
            "ref_type": ref_type.get("name") if ref_type is not None else None,
            "library_id": library,
            "library_path": library_path,
            "display": cite.findtext("DisplayText", ""),
        })
    return result


def data_cites(nodes):
    for node in nodes:
        if not node.text:
            continue
        decoded = base64.b64decode("".join(node.text.split()), validate=True).decode("utf-8-sig")
        yield parse_cites(decoded)


def temp_citation(records, narrative=False):
    if narrative and len(records) != 1:
        raise ValueError("Narrative groups require independent CWYW validation")
    parts = []
    seen = set()
    for r in records:
        author, year, number = r["author"].strip(), str(r["year"]).strip(), r["rec_num"]
        if (not author or not (r.get("title") or r.get("doi")) or re.search(r"[,{}#;\\@\x00-\x1f]", author)
                or not YEAR.fullmatch(year) or type(number) is not int or number <= 0):
            raise ValueError("Unsafe or incomplete EndNote temporary citation metadata")
        if number in seen:
            raise ValueError("Duplicate record within a citation group")
        seen.add(number)
        parts.append(f"{author}, {year} #{number}" + ("@@author-year" if narrative else ""))
    return "{" + "; ".join(parts) + "}" if parts else ""


def valid_archive(archive: ZipFile):
    names = archive.namelist()
    if len(names) != len(set(names)) or MAIN not in names:
        raise ValueError("Missing document.xml or duplicate ZIP entries")
    if any(name.startswith(("_xmlsignatures/", "word/vba")) for name in names):
        raise ValueError("Signed or macro-containing Word packages are unsupported")
