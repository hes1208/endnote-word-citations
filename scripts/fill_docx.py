"""Table mapping mode. Prepare temporary citations in a new Word copy."""
from __future__ import annotations

import argparse

from enw_common import W, data_path, docx_bytes, read_json, temp_citation, write_json
from pipeline import build_plan, execute, get_snapshot
from word_package import protected_paragraphs, safe_span, story_paragraphs, visible


def table_settings(mapping, aliases, table, match_col, target_col, skip_rows):
    if (min(table, match_col, target_col) < 1 or match_col == target_col
            or skip_rows < 0 or not isinstance(mapping, dict)):
        raise ValueError("Invalid table coordinates or mapping")
    for key, labels in mapping.items():
        if not isinstance(labels, list) or any(type(label) not in (str, int) for label in labels):
            raise ValueError(f"Expected a list of reference labels for {key!r}")
    return {"mapping": mapping, "aliases": aliases, "table": table,
            "match_col": match_col, "target_col": target_col, "skip_rows": skip_rows}


def scan_table(root, records, options):
    pars = {p: i for i, p in enumerate(story_paragraphs(root))}
    inherited = protected_paragraphs(root)
    lookup = {str(r["rec_num"]): r for r in records}
    for key, number in options["aliases"].items():
        if type(number) not in (str, int):
            raise ValueError(f"Invalid record alias: {key!r}")
        if key in lookup and str(number) != key:
            raise ValueError(f"Alias shadows a record number: {key!r}")
        lookup[key] = lookup.get(str(number))

    body = root.find(W + "body")
    tables = body.findall(W + "tbl")
    if options["table"] > len(tables):
        raise ValueError("Requested top-level table does not exist")
    table = tables[options["table"] - 1]
    positions = []
    provided = set()
    for i, row in enumerate(table.findall(W + "tr"), 1):
        if i <= options["skip_rows"]:
            continue
        result = {"id": f"table{options['table']}-row{i}", "row": i}
        positions.append(result)
        cells = row.findall(W + "tc")
        props = list(row.iter(W + "tcPr")) + list(row.iter(W + "trPr"))
        merges = {W + tag for tag in ("gridSpan", "vMerge", "hMerge", "gridBefore", "gridAfter")}
        if (any(n.tag in merges for p in props for n in p)
                or len(cells) != len(row) - len(row.findall(W + "trPr"))
                or max(options["match_col"], options["target_col"]) > len(cells)):
            result.update(status="UNSUPPORTED", reason="merged, wrapped or missing cells")
            continue
        match_cell = cells[options["match_col"] - 1]
        target = cells[options["target_col"] - 1]
        key = visible(match_cell).strip()
        result["key"] = key
        labels = options["mapping"].get(key)
        if labels is None:
            result.update(status="NOT_FOUND", reason="missing row mapping")
            continue
        provided.add(key)
        if not labels:
            result["status"] = "EMPTY_BY_DESIGN"
            continue
        missing = [label for label in labels if not lookup.get(str(label))]
        if missing:
            result.update(status="NOT_FOUND", missing_labels=missing)
            continue
        target_pars = target.findall(W + "p")
        if (len(target_pars) != 1 or any(n.tag not in (W + "p", W + "tcPr") for n in target)
                or visible(target) or target_pars[0] not in pars
                or pars[target_pars[0]] in inherited or not safe_span(target_pars[0], 0, 0)):
            result.update(status="UNSUPPORTED", reason="non-empty or protected target cell")
            continue
        rows = [lookup[str(label)] for label in labels]
        try:
            temporary = temp_citation(rows)
        except ValueError as exc:
            result.update(status="UNSUPPORTED", reason=str(exc))
            continue
        result.update(status="MATCHED", paragraph=pars[target_pars[0]], start=0, end=0,
                      original="", kind="parenthetical", records=rows, temporary=temporary)
    for key in sorted(set(options["mapping"]) - provided):
        positions.append({"id": f"unmapped:{key}", "status": "NOT_FOUND", "reason": "mapping key not located"})
    return positions


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--src", required=True)
    ap.add_argument("--dst")
    ap.add_argument("--mapping", required=True)
    ap.add_argument("--recnums", required=True)
    ap.add_argument("--aliases")
    ap.add_argument("--library-id", required=True)
    ap.add_argument("--group", required=True)
    ap.add_argument("--table", type=int, default=1)
    ap.add_argument("--match-col", type=int, default=2)
    ap.add_argument("--target-col", type=int, default=3)
    ap.add_argument("--skip-rows", type=int, default=1)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-convert", action="store_true", help=argparse.SUPPRESS)
    ap.add_argument("--report", default="fill_report.json")
    args = ap.parse_args()
    try:
        if not args.dry_run and not args.dst:
            ap.error("--dst is required unless --dry-run is set")
        if data_path(args.report, ".json").exists():
            raise ValueError("Use a new .json path for --report")
        snapshot, snap_hash = get_snapshot(args.recnums, args.library_id, args.group)
        options = table_settings(read_json(args.mapping), read_json(args.aliases) if args.aliases else {},
                                 args.table, args.match_col, args.target_col, args.skip_rows)
        plan = build_plan(docx_bytes(args.src), snapshot, snap_hash, "table", options)
        if not args.dry_run:
            result = execute(args.src, args.dst, plan, args.recnums)
            result["plan"] = plan
        else:
            result = plan
        write_json(args.report, result)
        if result.get("pass") is False:
            raise SystemExit(1)
    except (ValueError, OSError) as exc:
        ap.exit(2, f"{exc}\n")


if __name__ == "__main__":
    main()
