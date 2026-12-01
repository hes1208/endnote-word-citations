"""Build and revalidate source- and library-bound citation plans."""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime
from io import BytesIO
from zipfile import ZipFile

from author_year import author_index, norm, resolve, scan
from enw_common import W, data_path, digest, docx_bytes, read_json, valid_archive, xml, write_json
from word_package import load_main, update_blockers, write_copy


def get_snapshot(path, library_id, group):
    path = data_path(path, ".json")
    data = path.read_bytes()
    snapshot = read_json(path)
    if path.read_bytes() != data:
        raise ValueError("Snapshot changed while reading")
    if (snapshot.get("schema") != 1 or snapshot.get("group_scope") != "operator_attested"
            or snapshot.get("library_id") != library_id or snapshot.get("group") != group
            or not library_id.strip() or not group.strip()):
        raise ValueError("Snapshot identity or group attestation mismatch")
    captured = datetime.fromisoformat(snapshot["captured_at_utc"])
    if captured.tzinfo is None:
        raise ValueError("Snapshot timestamp must include a time zone")
    rows = snapshot["records"]
    nums = set()
    for r in rows:
        number = r["rec_num"]
        if (r["library_id"] != library_id or type(number) is not int or number <= 0
                or number in nums or not isinstance(r["authors"], list)
                or not all(isinstance(a, str) and a.strip() for a in r["authors"])
                or not all(isinstance(r.get(k), str) for k in ("year", "author", "title", "doi"))):
            raise ValueError("Incomplete or conflicting record identity in snapshot")
        nums.add(number)
    if not nums or len(nums) != snapshot["count"]:
        raise ValueError("Group snapshot count is incomplete")
    return snapshot, digest(data)


def special_stories(data):
    affected = []
    with ZipFile(BytesIO(data)) as archive:
        valid_archive(archive)
        for name in archive.namelist():
            if name.startswith(("word/header", "word/footer", "word/endnotes", "word/footnotes", "word/comments")) and name.endswith(".xml"):
                if any((n.text or "").strip() for n in xml(archive.read(name)).iter(W + "t")):
                    affected.append(name)
    root = load_main(data)
    if any((n.text or "").strip() for box in root.iter(W + "txbxContent") for n in box.iter(W + "t")):
        affected.append("body/textboxes")
    return sorted(affected)


def build_plan(data, snapshot, snap_hash, mode, options):
    rows = snapshot["records"]
    root = load_main(data)
    if mode == "author-year":
        aliases = {norm(k): norm(v) for k, v in options.get("author_aliases", {}).items()}
        if (not all(k and v for k, v in aliases.items())
                or len(aliases) != len(options.get("author_aliases", {}))):
            raise ValueError("Empty or conflicting normalized author aliases")
        positions = scan(root, author_index(rows, aliases))
        evidence = options.get("evidence", {})
        by_id = {p["id"]: p for p in positions}
        for id_, mentions in evidence.items():
            if id_ not in by_id or by_id[id_]["status"] != "CANDIDATE":
                raise ValueError(f"Evidence location is absent or protected: {id_}")
            for index, facts in mentions.items():
                if (index not in {str(i) for i in range(1, len(by_id[id_]["mentions"]) + 1)}
                        or set(facts) not in ({"doi"}, {"title"})
                        or not all(isinstance(v, str) and v.strip() for v in facts.values())):
                    raise ValueError(f"Invalid DOI or title evidence: {id_}/{index}")
        resolve(positions, rows, aliases, evidence)
    elif mode == "table":
        from fill_docx import scan_table, table_settings
        positions = scan_table(root, rows, table_settings(**options))
    else:
        raise ValueError("Unknown citation mode")
    planned = [p for p in positions if p["status"] == "MATCHED"]
    return {
        "schema": 1, "mode": mode, "source_sha256": digest(data), "snapshot_sha256": snap_hash,
        "library_id": snapshot["library_id"], "group": snapshot["group"], "options": options,
        "positions": positions, "statuses": dict(Counter(p["status"] for p in positions)),
        "matched_occurrences": sum(len(p["records"]) for p in planned),
        "matched_distinct_records": len({r["rec_num"] for p in planned for r in p["records"]}),
        "update_blockers": update_blockers(data), "unsupported_stories": special_stories(data),
    }


def validate_plan(src, plan, snapshot_path):
    data = docx_bytes(src)
    if digest(data) != plan.get("source_sha256"):
        raise ValueError("Source fingerprint changed")
    snapshot, snap_hash = get_snapshot(snapshot_path, plan["library_id"], plan["group"])
    if snap_hash != plan.get("snapshot_sha256"):
        raise ValueError("Snapshot fingerprint changed")
    rebuilt = build_plan(data, snapshot, snap_hash, plan["mode"], plan["options"])
    if rebuilt != plan:
        raise ValueError("Plan content differs from the reproducible scan and match result")
    return data


def execute(src, dst, plan, snapshot_path):
    validate_plan(src, plan, snapshot_path)
    changes = [p for p in plan["positions"] if p["status"] == "MATCHED"]
    result = write_copy(src, dst, plan["source_sha256"], changes)
    from verify_citations import verify
    audit = verify(src, dst, plan, pending=True)
    result["pending_audit"] = audit
    if not audit["integrity_pass"]:
        result.update(state="BLOCKED", **{"pass": False})
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    commands = ap.add_subparsers(dest="command", required=True)
    dry = commands.add_parser("dry-run")
    dry.add_argument("--src", required=True)
    dry.add_argument("--snapshot", required=True)
    dry.add_argument("--library-id", required=True)
    dry.add_argument("--group", required=True)
    dry.add_argument("--author-aliases")
    dry.add_argument("--evidence")
    dry.add_argument("--out", required=True)
    for cmd in ("apply", "verify"):
        parser = commands.add_parser(cmd)
        parser.add_argument("--src", required=True)
        parser.add_argument("--snapshot", required=True)
        parser.add_argument("--plan", required=True)
        parser.add_argument("--dst" if cmd == "apply" else "--doc", required=True)
        parser.add_argument("--out", required=True)
        if cmd == "verify":
            parser.add_argument("--pending", action="store_true")
    args = ap.parse_args()
    try:
        if data_path(args.out, ".json").exists():
            raise ValueError("The report must be a new .json file")
        if args.command == "dry-run":
            snapshot, sha = get_snapshot(args.snapshot, args.library_id, args.group)
            options = {key: read_json(path) for key, path in (
                ("author_aliases", args.author_aliases), ("evidence", args.evidence)) if path}
            report = build_plan(docx_bytes(args.src), snapshot, sha, "author-year", options)
        else:
            plan = read_json(args.plan)
            if args.command == "apply":
                report = execute(args.src, args.dst, plan, args.snapshot)
            else:
                from verify_citations import verify
                validate_plan(args.src, plan, args.snapshot)
                report = verify(args.src, args.doc, plan, pending=args.pending)
        write_json(args.out, report)
        if report.get("pass") is False and not (
            args.command == "verify" and args.pending and report["integrity_pass"]
        ):
            raise SystemExit(1)
    except (ValueError, OSError, KeyError, TypeError) as exc:
        ap.exit(2, f"{exc}\n")


if __name__ == "__main__":
    main()
