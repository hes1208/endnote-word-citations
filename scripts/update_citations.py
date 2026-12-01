"""Check whether a prepared copy is eligible for an operator-run CWYW Update."""
from __future__ import annotations

import argparse
from pathlib import Path

from enw_common import digest, docx_bytes, read_json, write_json
from pipeline import validate_plan
from verify_citations import verify


def handoff(src, doc, plan, snapshot):
    validate_plan(src, plan, snapshot)
    checked = verify(src, doc, plan, pending=True)
    blockers = list(checked["update_blockers"])
    if not checked["integrity_pass"] or not checked["planned"]:
        blockers.append("pending_copy_failed_integrity_check")
    if not Path(doc).stem.lower().endswith("_pending"):
        blockers.append("pending_copy_name_required")
    return {
        "state": "BLOCKED" if blockers else "READY_FOR_OPERATOR",
        "formatted": False, "operator_must_confirm": ["isolated target copy full path",
             "library and group", "Word CWYW availability and current output style",
             "no unexpected dialog", "document without user edits"],
        "pending_sha256": digest(docx_bytes(doc)), "library_id": plan["library_id"],
        "group": plan["group"], "blockers": blockers, "pending_audit": checked,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    for name in ("src", "doc", "plan", "snapshot", "out"):
        ap.add_argument("--" + name, required=True)
    args = ap.parse_args()
    try:
        result = handoff(args.src, args.doc, read_json(args.plan), args.snapshot)
        write_json(args.out, result)
        return 2 if result["blockers"] else 0
    except (ValueError, OSError, KeyError, TypeError) as exc:
        ap.exit(2, f"{exc}\n")


if __name__ == "__main__":
    raise SystemExit(main())
