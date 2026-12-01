"""Build a group snapshot from EndNote native XML or genuine CWYW fields in a scratch DOCX."""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
from pathlib import Path

from lxml.etree import XMLSyntaxError

from enw_common import cite_text, data_path, digest, docx_bytes, write_json, xml
from verify_citations import bibliography_range
from word_package import Field, load_main, pieces, story_paragraphs, visible


def harvest(path, library_id, group, count):
    if not library_id.strip() or not group.strip() or count <= 0:
        raise ValueError("Library identity, group and independent group count are required")
    data = docx_bytes(path)
    fields = []
    root = load_main(data)
    for par in bibliography_range(root):
        par.getparent().remove(par)
    for par in story_paragraphs(root):
        for item in pieces(par):
            if isinstance(item, Field) and item.kind in ("EN.CITE", "EN.REFLIST"):
                if item.kind == "EN.CITE":
                    fields.append(item)
            elif isinstance(item, Field) or visible(item).strip():
                raise ValueError("Use an isolated scratch Word document containing only EndNote citations and its bibliography")
    by_number = {}
    for field in fields:
        for record in field.records():
            if record["library_id"] != library_id:
                raise ValueError("Record library identity differs from the expected EndNote database ID")
            record.pop("display", None)
            previous = by_number.get(record["rec_num"])
            if previous is not None and previous != record:
                raise ValueError("Conflicting records for one RecNum")
            by_number[record["rec_num"]] = record
    return snapshot(by_number.values(), library_id, group, count, "scratch_sha256", data)


def snapshot(records, library_id, group, count, digest_key, data):
    if not library_id.strip() or not group.strip() or count <= 0:
        raise ValueError("Library identity, group and independent group count are required")
    records = sorted(records, key=lambda r: r["rec_num"])
    if any(r["library_id"] != library_id for r in records):
        raise ValueError("Record library identity differs from the expected EndNote database ID")
    if len(records) != count:
        raise ValueError(f"Group count mismatch: expected {count}, harvested {len(records)}")
    return {"schema": 1, "library_id": library_id, "group": group,
            "count": count, "group_scope": "operator_attested",
            "captured_at_utc": datetime.now(timezone.utc).isoformat(),
            digest_key: digest(data), "records": records}


def native_records(data):
    """Extract identity and citation metadata from a current EndNote File > Export XML file."""
    root = xml(data)
    containers = root.findall("records")
    if root.tag != "xml" or len(containers) != 1 or not len(containers[0]):
        raise ValueError("Expected a nonempty EndNote native XML export")
    numbers = set()
    records = []
    for record in containers[0]:
        if record.tag != "record":
            raise ValueError("Unexpected entry in EndNote XML records")
        num = int(cite_text(record, "rec-number") or "0")
        if num <= 0 or num in numbers:
            raise ValueError("Missing, invalid or duplicate EndNote record number")
        numbers.add(num)
        keys = record.findall("foreign-keys/key[@app='EN']")
        if len(keys) != 1 or not keys[0].get("db-id", "").strip() or (keys[0].text or "").strip() != str(num):
            raise ValueError(f"Missing or inconsistent EndNote database identity for record {num}")

        authors = ["".join(a.itertext()).strip() for a in record.findall("contributors/authors/author")]
        if not all(authors):
            authors = []
        # An exported author in EndNote's "Family, Given" or "Organization," form
        # supplies a hint for the temporary citation. CWYW verifies the record.
        first = authors[0].partition(",")[0].strip() if authors else ""
        ref_type = record.find("ref-type")
        records.append({
            "rec_num": num, "library_id": keys[0].get("db-id").strip(),
            "author": first, "authors": authors, "year": cite_text(record, "dates/year"),
            "title": cite_text(record, "titles/title"), "doi": cite_text(record, "electronic-resource-num"),
            "journal": cite_text(record, "titles/secondary-title"),
            "url": cite_text(record, "urls/web-urls/url"),
            "ref_type": ref_type.get("name") if ref_type is not None else None,
        })
    return records


def harvest_native_xml(path, library_id, group, count):
    data = data_path(path, ".xml").read_bytes()
    return snapshot(native_records(data), library_id, group, count, "native_xml_sha256", data)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    source = ap.add_mutually_exclusive_group(required=True)
    source.add_argument("--scratch", help="Word scratch document with genuine CWYW fields")
    source.add_argument("--native-xml", help="Local EndNote File > Export XML for the entire current group")
    ap.add_argument("--library-id")
    ap.add_argument("--group")
    ap.add_argument("--expected-count", type=int)
    ap.add_argument("--confirm-entire-group", action="store_true")
    ap.add_argument("--inspect", action="store_true", help="Print observed db-ids and counts, without creating a snapshot")
    ap.add_argument("--out")
    args = ap.parse_args()
    try:
        if args.inspect:
            if args.native_xml:
                records = native_records(data_path(args.native_xml, ".xml").read_bytes())
            else:
                root = load_main(docx_bytes(args.scratch))
                records = [record for par in story_paragraphs(root)
                           for field in pieces(par) if isinstance(field, Field) and field.kind == "EN.CITE"
                           for record in field.records()]
            ids = {}
            for record in records:
                ids.setdefault(record["library_id"], set()).add(record["rec_num"])
            for key, numbers in sorted(ids.items(), key=lambda p: str(p[0])):
                print(f"{key}: {len(numbers)}")
            return
        if not (args.confirm_entire_group and args.out and args.library_id and args.group and args.expected_count):
            ap.error("Provide the group, independently confirmed group count, db-id, --confirm-entire-group and --out")
        inputs = args.native_xml or args.scratch
        if Path(args.out).resolve() == Path(inputs).resolve():
            raise ValueError("Snapshot path aliases the input file")
        builder = harvest_native_xml if args.native_xml else harvest
        write_json(args.out, builder(inputs, args.library_id, args.group, args.expected_count))
    except (ValueError, OSError, XMLSyntaxError) as exc:
        ap.exit(2, f"{exc}\n")


if __name__ == "__main__":
    main()
