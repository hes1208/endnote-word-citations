"""Audit each planned citation and compare the surrounding Word package."""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZipFile

from author_year import doi, names, norm
from enw_common import MAIN, TEMP, W, digest, docx_bytes, read_json, valid_archive, write_json, xml
from word_package import Field, PROOF, load_main, pieces, run_style, signature, simple_run, span_style, story_paragraphs, visible


def bibliography_range(root):
    """Recognize a single trailing top-level bibliography field (possibly multiparagraph)."""
    body = root.find(W + "body")
    nodes = [n for n in body if n.tag != W + "sectPr"]
    possible = []
    for i, par in enumerate(nodes):
        if par.tag != W + "p":
            continue
        instruction = "".join(n.text or "" for n in par.iter(W + "instrText"))
        if re.fullmatch(r"\s*ADDIN\s+EN\.REFLIST\s*", instruction):
            possible.append(i)
    if not possible:
        return []
    if len(possible) != 1:
        raise ValueError("Multiple bibliography fields")
    tail = nodes[possible[0]:]
    if any(p.tag != W + "p" for p in tail):
        raise ValueError("Bibliography is not an isolated trailing block")
    state = "before"
    for par in tail:
        for run in par:
            if run.tag == W + "pPr":
                continue
            if run.tag != W + "r":
                raise ValueError("Unsupported bibliography structure")
            for n in run:
                if n.tag in (W + "fldChar", W + "instrText") and state == "after":
                    raise ValueError("Unexpected field after bibliography")
                if n.tag == W + "fldChar":
                    k = n.get(W + "fldCharType")
                    transition = {("before", "begin"): "code", ("code", "separate"): "result",
                                  ("result", "end"): "after"}
                    if (state, k) not in transition:
                        raise ValueError("Unexpected bibliography field boundary")
                    state = transition[state, k]
                elif n.tag == W + "instrText":
                    if state != "code":
                        raise ValueError("Unexpected bibliography instruction")
                elif n.tag == W + "t" and state != "result" and (n.text or "").strip():
                    raise ValueError("Non-bibliography text surrounds the bibliography")
                elif n.tag not in {W + "t", W + "rPr", W + "instrText", W + "tab", W + "br"}:
                    raise ValueError("Unsupported bibliography content")
                elif n.tag in {W + "tab", W + "br"} and state != "result":
                    raise ValueError("Non-bibliography formatting surrounds the bibliography")
    if state != "after":
        raise ValueError("Bibliography field is incomplete")
    return tail


def tokens(par):
    for item in pieces(par):
        if isinstance(item, Field):
            yield item if item.kind == "EN.CITE" else ("opaque", tuple(map(signature, item.nodes)))
        elif simple_run(item):
            style = run_style(item)
            yield from ((char, style) for char in visible(item))
        elif item.tag != PROOF:
            yield ("opaque", (signature(item),))


def comparable(token):
    return ("old_citation", tuple(map(signature, token.nodes))) if isinstance(token, Field) else token


def identity(r):
    return (r["rec_num"], r["library_id"], norm(r["author"]), norm(r["year"]),
            norm(r["title"]), doi(r["doi"]), tuple(norm(a) for a in r["authors"]))


def display_ok(display, change):
    display = display.strip().replace("（", "(").replace("）", ")")
    if not display or TEMP.search(display):
        return False
    years = ([m["year"] for m in change["mentions"]] if change.get("mentions")
             else [r["year"] for r in change["records"]])
    if not all(re.search(rf"(?<!\d){re.escape(year)}{'' if len(year) > 4 else '[a-z]?'}(?![a-z0-9])",
                         display, re.I) for year in years):
        return False
    rendered = norm(display)
    for record in change["records"]:
        authors = {norm(record["author"])}
        if record["authors"]:
            authors.update(names(record["authors"][0]))
        if not any(re.search(rf"(?<![A-Za-z]){re.escape(a)}(?![A-Za-z])", rendered)
                   for a in authors if a):
            return False
    if change["kind"] == "narrative":
        return bool(re.fullmatch(r"[^()]*[^\W\d_][^()]*\(\s*\d{4}[a-z]?\s*\)", display, re.I))
    return display.startswith("(") and display.endswith(")")


def compare_paragraph(before, after, changes, pending):
    original = list(tokens(before))
    observed = list(tokens(after))
    if not changes:
        return [], [comparable(t) for t in original] == [comparable(t) for t in observed]
    details = []
    expected_offset = observed_offset = 0
    intact = True
    for change in changes:
        start, end = change["start"], change["end"]
        count = start - expected_offset
        if list(map(comparable, original[expected_offset:start])) != list(map(
                comparable, observed[observed_offset:observed_offset + count])):
            intact = False
        observed_offset += count
        expected_offset = end
        problem = None
        text = None
        if pending:
            block = observed[observed_offset:observed_offset + len(change["temporary"])]
            text = "".join(t[0] for t in block if not isinstance(t, Field) and len(t[0]) == 1)
            style = span_style(before, start, end) if end > start else None
            if text != change["temporary"]:
                problem = "Temporary citation is missing or changed"
            elif end > start and any(t[1] != style for t in block):
                problem = "Temporary citation changed the source citation formatting"
            observed_offset += len(change["temporary"])
        else:
            item = observed[observed_offset] if observed_offset < len(observed) else None
            observed_offset += 1
            if not isinstance(item, Field):
                problem = "Expected EN.CITE field at the planned position"
            else:
                text = item.display
                try:
                    actual = sorted(identity(r) for r in item.records())
                    expected = sorted(identity(r) for r in change["records"])
                    if actual != expected:
                        problem = "Citation record identity or occurrence count differs"
                    elif not display_ok(text, change):
                        problem = "Citation result does not show the expected author–year form"
                except (ValueError, TypeError) as exc:
                    problem = str(exc)
        details.append({"id": change["id"], "pass": problem is None, "display": text,
                        "error": problem, "occurrences": len(change["records"])})
    intact &= list(map(comparable, original[expected_offset:])) == list(map(comparable, observed[observed_offset:]))
    return details, intact


def other_parts(src, dst):
    with ZipFile(BytesIO(src)) as x, ZipFile(BytesIO(dst)) as y:
        valid_archive(x)
        valid_archive(y)
        old, new = set(x.namelist()), set(y.namelist())
        differences = old ^ new
        if x.comment != y.comment:
            differences.add("ZIP comment")
        for name in (old & new) - {MAIN}:
            a, b = x.read(name), y.read(name)
            if a == b:
                continue
            if ((name.endswith((".xml", ".rels")))
                    and signature(xml(a)) == signature(xml(b))):
                continue
            differences.add(name)
    return sorted(differences)


def verify(src, dst, plan, pending=False):
    source, output = docx_bytes(src), docx_bytes(dst)
    if Path(src).samefile(dst) or digest(source) != plan["source_sha256"]:
        raise ValueError("Source identity changed or output aliases source")
    old, new = load_main(source), load_main(output)
    changes = {}
    for position in plan["positions"]:
        if position["status"] == "MATCHED":
            changes.setdefault(position["paragraph"], []).append(position)
    details, diffs = [], []
    bibliography = []
    if not pending and "preexisting_endnote_field" not in plan["update_blockers"]:
        try:
            bibliography = bibliography_range(new)
            for par in bibliography:
                par.getparent().remove(par)
        except ValueError as exc:
            diffs.append(str(exc))
    old_pars, new_pars = story_paragraphs(old), story_paragraphs(new)
    if len(old_pars) != len(new_pars):
        diffs.append("Paragraph count changed outside the bibliography")
    for i, (left, right) in enumerate(zip(old_pars, new_pars)):
        entries = sorted(changes.get(i, []), key=lambda c: c["start"])
        findings, intact = compare_paragraph(left, right, entries, pending)
        details.extend(findings)
        if not intact:
            diffs.append(f"Paragraph {i + 1}: text, field or formatting outside the planned ranges changed")
        for par in (left, right):
            for n in list(par):
                if n.tag != W + "pPr":
                    par.remove(n)
    if signature(old) != signature(new):
        diffs.append("Document structure or paragraph properties changed")
    parts = other_parts(source, output)
    leftovers = [] if pending else [m.group() for par in story_paragraphs(load_main(output))
                                    for m in TEMP.finditer(visible(par))]
    unresolved = [p["id"] for p in plan["positions"]
                  if p["status"] not in {"MATCHED", "ALREADY_CITED", "EMPTY_BY_DESIGN"}]
    expected_count = sum(map(len, changes.values()))
    integrity = (not (diffs or parts or leftovers) and len(details) == expected_count
                 and all(d["pass"] for d in details))
    return {
        "pass": bool(not pending and expected_count and integrity and not unresolved
                     and not plan["unsupported_stories"] and not plan["update_blockers"]),
        "integrity_pass": integrity, "pending": pending, "planned": expected_count,
        "verified_dynamic_fields": sum(d["pass"] for d in details) if not pending else 0,
        "verified_occurrences": sum(d["occurrences"] for d in details if d["pass"]) if not pending else 0,
        "positions": details, "unresolved": unresolved,
        "update_blockers": plan["update_blockers"], "unsupported_stories": plan["unsupported_stories"],
        "noncitation_differences": diffs, "changed_package_parts": parts,
        "remaining_main_story_temporary_citations": leftovers, "new_bibliography_paragraphs": len(bibliography),
    }


def main():
    from pipeline import main as pipeline_main
    import sys
    sys.argv.insert(1, "verify")
    pipeline_main()


if __name__ == "__main__":
    main()
