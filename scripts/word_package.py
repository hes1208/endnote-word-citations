"""Inspect and splice ordinary Word runs without launching Word or rebuilding the package."""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass
from io import BytesIO
import re
import unicodedata
from zipfile import ZipFile

from lxml import etree

from enw_common import MAIN, TEMP, W, data_cites, data_path, digest, docx_bytes, parse_cites, valid_archive, xml


BLOCKED = {W + name for name in (
    "txbxContent", "sdt", "ins", "del", "moveFrom", "moveTo", "customXml", "object",
)}
BIB_HEAD = re.compile(r"^\s*(?:references|bibliography|literature cited|参考文献|引用文献)\s*[:：]?\s*$", re.I)
BIB_STYLE = re.compile(r"(?:bibliography|references|endnotebibliography|参考文献)", re.I)
WORD_GENERATED_NS = {"http://schemas.microsoft.com/office/word/2010/wordml"}
PROOF = W + "proofErr"
VOLATILE = {W + name for name in ("rsidR", "rsidRPr", "rsidDel", "rsidP", "rsidRDefault", "rsidSect")}
VOLATILE.update(f"{{{ns}}}{name}" for ns in WORD_GENERATED_NS for name in ("paraId", "textId"))


def signature(node):
    """Compare XML names, attributes, text and structure independent of namespace prefixes."""
    return (
        node.tag if isinstance(node.tag, str) else str(node.tag),
        tuple(sorted((k, v) for k, v in node.attrib.items() if k not in VOLATILE)),
        node.text or "", tuple(signature(c) for c in node), node.tail or "",
    )


def visible(node):
    return "".join(t.text or "" for t in node.iter(W + "t"))


def simple_run(run):
    return (run.tag == W + "r" and
            [child.tag for child in run if child.tag != W + "rPr"] == [W + "t"])


def run_style(run):
    props = run.find(W + "rPr")
    return (tuple(sorted((k, v) for k, v in run.attrib.items() if k not in VOLATILE)),
            signature(props) if props is not None else None)


@dataclass
class Field:
    instruction: str
    nodes: list
    display: str

    @property
    def kind(self):
        match = re.match(r"\s*ADDIN\s+(EN\.CITE(?:\.DATA)?|EN\.REFLIST)(?=\s|$)", self.instruction)
        return match.group(1) if match else ""

    def records(self):
        if self.kind != "EN.CITE":
            raise ValueError("Expected a complete EN.CITE field")
        payloads = []
        offset = self.instruction.find("<EndNote")
        encoded = self.instruction.find("&lt;EndNote")
        if offset == -1:
            offset = encoded
        if offset >= 0:
            payloads.append(parse_cites(self.instruction[offset:]))
        payloads.extend(data_cites(d for n in self.nodes for d in n.iter(W + "fldData")))
        populated = [p for p in payloads if p]
        if not populated:
            raise ValueError("EN.CITE field has no readable records")
        preferred = max(populated, key=lambda rows: sum(bool(r["title"]) + bool(r["authors"]) for r in rows))
        numbers = sorted(r["rec_num"] for r in preferred)
        for rows in populated:
            if sorted(r["rec_num"] for r in rows) != numbers:
                raise ValueError("Conflicting EndNote payloads in a field")
            baseline = sorted(preferred, key=lambda r: r["rec_num"])
            for a, b in zip(baseline, sorted(rows, key=lambda r: r["rec_num"])):
                if any(a[k] and b[k] and a[k] != b[k] for k in ("library_id", "title", "doi", "year", "author")):
                    raise ValueError("Conflicting record identity in a field")
        return preferred


def pieces(par):
    """Yield direct runs, opaque structures and complete paragraph-local fields."""
    current, instructions, result = [], [], []
    depth = 0
    separated = False
    for child in par:
        if child.tag == W + "pPr":
            continue
        if child.tag == W + "fldSimple":
            yield Field(child.get(W + "instr", ""), [child], visible(child))
            continue
        marker = child.find(W + "fldChar") if child.tag == W + "r" else None
        kind = marker.get(W + "fldCharType") if marker is not None else None
        if kind == "begin":
            if depth == 0:
                current, instructions, result, separated = [], [], [], False
            depth += 1
        if depth == 0:
            yield child
            continue
        current.append(child)
        if depth == 1 and kind == "separate":
            separated = True
        if depth == 1 and not separated:
            instructions.extend(n.text or "" for n in child.iter(W + "instrText"))
        if depth == 1 and separated:
            result.append(visible(child))
        if kind == "end":
            depth -= 1
            if depth == 0:
                if separated and instructions:
                    yield Field("".join(instructions), current, "".join(result))
                else:
                    yield from current
    yield from (current if depth else [])


def editable_runs(par):
    style = par.find(f"{W}pPr/{W}pStyle")
    if (any(a.tag in BLOCKED for a in par.iterancestors())
            or (style is not None and (style.get(W + "val", "").upper().startswith("TOC")
                                      or BIB_STYLE.search(style.get(W + "val", ""))))):
        return None
    runs = [n for n in par if n.tag not in {W + "pPr", PROOF}]
    unsafe_properties = {W + n for n in ("rPrChange", "pPrChange", "vanish", "webHidden", "specVanish", "rStyle")}
    if any(n.tag in unsafe_properties for n in par.iter()):
        return None
    return runs if all(simple_run(n) for n in runs) else None


def story_paragraphs(root):
    """List body paragraphs in stable XML order; nested textbox paragraphs are opaque."""
    return [p for p in root.find(W + "body").iter(W + "p")
            if not any(a.tag == W + "p" for a in p.iterancestors())]


def protected_paragraphs(root):
    """Track field depth including fields that cross paragraphs, such as TOCs."""
    depth = 0
    inherited = set()
    bibliography = False
    for index, par in enumerate(story_paragraphs(root)):
        if BIB_HEAD.fullmatch(visible(par)):
            bibliography = True
        if depth or bibliography:
            inherited.add(index)
        for node in par.iter(W + "fldChar"):
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                depth += 1
            elif kind == "end":
                if not depth:
                    inherited.add(index)
                depth = max(0, depth - 1)
    return inherited


def run_offsets(runs, start, end):
    offset = 0
    affected = []
    for run in runs:
        text = visible(run)
        limit = offset + len(text)
        if offset < end and start < limit:
            affected.append((run, offset, limit))
        offset = limit
    return affected


def proof_marks(par, start, end):
    """Return proofing pairs contained in the edit or reject a crossing boundary."""
    offset = 0
    opens = {}
    contained = []
    for node in par:
        if node.tag != PROOF:
            offset += len(visible(node))
            continue
        kind = node.get(W + "type", "")
        category = kind.removesuffix("Start").removesuffix("End")
        if kind in ("spellStart", "gramStart") and category not in opens:
            opens[category] = (node, offset)
        elif kind in ("spellEnd", "gramEnd") and category in opens:
            opening, begin = opens.pop(category)
            if start <= begin < offset <= end:
                contained.extend([opening, node])
            elif begin < end and start < offset:
                return None
        else:
            return None
    return None if opens else contained


def hint_only_punctuation(run, start, end):
    text = visible(run)
    if (start != 0 or end != len(text) or any(k not in VOLATILE for k in run.attrib)
            or not all(unicodedata.category(c).startswith("P") for c in text)):
        return False
    props = run.find(W + "rPr")
    if props is None or props.attrib or len(props) != 1:
        return False
    fonts = props[0]
    return fonts.tag == W + "rFonts" and dict(fonts.attrib) == {W + "hint": "eastAsia"}


def span_donor(par, runs, start, end):
    touched = run_offsets(runs, start, end)
    if not touched or proof_marks(par, start, end) is None:
        return None
    substantive = [r for r, lo, hi in touched
                   if not hint_only_punctuation(r, max(start - lo, 0), min(end - lo, hi - lo))]
    donor = substantive[0] if substantive else touched[0][0]
    if any(run_style(r) != run_style(donor) for r in substantive):
        return None
    return donor


def safe_span(par, start, end):
    runs = editable_runs(par)
    if runs is None or not 0 <= start <= end <= len(visible(par)):
        return False
    if start == end:
        return not runs or (len(runs) == 1 and not visible(par))
    return span_donor(par, runs, start, end) is not None


def span_style(par, start, end):
    return run_style(span_donor(par, editable_runs(par), start, end))


def set_text(run, text):
    node = run.find(W + "t")
    node.text = text
    space = "{http://www.w3.org/XML/1998/namespace}space"
    if text != text.strip():
        node.set(space, "preserve")
    else:
        node.attrib.pop(space, None)


def splice(par, start, end, original, replacement):
    if visible(par)[start:end] != original or not safe_span(par, start, end):
        raise ValueError("Exact citation range or formatting changed")
    runs = editable_runs(par)
    if start == end:
        if runs:
            run = runs[0]
        else:
            run = etree.SubElement(par, W + "r")
            etree.SubElement(run, W + "t")
        set_text(run, replacement)
        return
    touched = run_offsets(runs, start, end)
    marks = proof_marks(par, start, end)
    first, offset, _ = touched[0]
    last, last_offset, _ = touched[-1]
    prefix, suffix = visible(first)[:start - offset], visible(last)[end - last_offset:]
    donor = deepcopy(span_donor(par, runs, start, end))
    set_text(donor, replacement)
    insert_at = par.index(first)
    if prefix:
        before = deepcopy(first)
        set_text(before, prefix)
        par.insert(insert_at, before)
        insert_at += 1
    par.insert(insert_at, donor)
    if suffix:
        after = deepcopy(last)
        set_text(after, suffix)
        par.insert(insert_at + 1, after)
    for mark in marks:
        par.remove(mark)
    for run, _, _ in touched:
        par.remove(run)


def settings_block_modified(archive):
    if "word/settings.xml" not in archive.namelist():
        return False
    settings = xml(archive.read("word/settings.xml"))
    flags = ("documentProtection", "writeProtection", "trackRevisions", "readOnlyRecommended")
    return any(n.get(W + "val") not in ("0", "false", "off")
               for flag in flags for n in settings.findall(W + flag))


def load_main(data):
    with ZipFile(BytesIO(data)) as archive:
        valid_archive(archive)
        if any(b"relationships/digital-signature" in archive.read(n)
               for n in archive.namelist() if n.endswith(".rels")):
            raise ValueError("Signed Word packages are unsupported")
        root = xml(archive.read(MAIN))
        if root.tag != W + "document" or root.find(W + "body") is None:
            raise ValueError("Unsupported Word document structure")
        return root


def update_blockers(data):
    reasons = set()
    with ZipFile(BytesIO(data)) as archive:
        if settings_block_modified(archive):
            reasons.add("protected_or_tracking")
        for name in archive.namelist():
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            root = xml(archive.read(name))
            for par in root.iter(W + "p"):
                if TEMP.search(visible(par)):
                    reasons.add("preexisting_temporary_citation")
                instr = "".join(n.text or "" for n in par.iter(W + "instrText"))
                instr += " ".join(n.get(W + "instr", "") for n in par.iter(W + "fldSimple"))
                if re.search(r"\bEN\.(?:CITE|REFLIST)\b", instr):
                    reasons.add("preexisting_endnote_field")
                if BIB_HEAD.fullmatch(visible(par)):
                    reasons.add("preexisting_bibliography_heading")
    return sorted(reasons)


def write_copy(src, dst, expected_digest, changes):
    data = docx_bytes(src)
    if digest(data) != expected_digest:
        raise ValueError("Source fingerprint changed")
    if not changes:
        raise ValueError("No authorized citation changes")
    target = data_path(dst, ".docx")
    if not target.stem.lower().endswith("_pending"):
        raise ValueError("Choose a new *_pending.docx path for the unfinished copy")
    root = load_main(data)
    pars = story_paragraphs(root)
    inherited = protected_paragraphs(root)
    with ZipFile(BytesIO(data)) as original:
        if settings_block_modified(original):
            raise ValueError("Document protection or tracking forbids writing")
        for c in sorted(changes, key=lambda c: (c["paragraph"], c["start"]), reverse=True):
            if c["paragraph"] in inherited:
                raise ValueError("Citation overlaps a protected story")
            splice(pars[c["paragraph"]], c["start"], c["end"], c["original"], c["temporary"])
        buffer = BytesIO()
        with ZipFile(buffer, "w") as archive:
            archive.comment = original.comment
            for item in original.infolist():
                content = (etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                           if item.filename == MAIN else original.read(item.filename))
                archive.writestr(item, content)
    if digest(docx_bytes(src)) != expected_digest:
        raise ValueError("Source changed during preparation")
    with target.open("xb") as out:
        out.write(buffer.getbuffer())
    return {"state": "PENDING_CWYW", "output": str(target.resolve()),
            "output_sha256": digest(buffer.getbuffer()), "changes": len(changes),
            "update_blockers": update_blockers(data)}
