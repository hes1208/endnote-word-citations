from __future__ import annotations

from datetime import datetime, timezone
from io import BytesIO
import json
import importlib.util
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from author_year import author_index, find_positions, narrative_pattern
from enw_common import MAIN, W, digest, docx_bytes, write_json
from fill_docx import table_settings
from harvest_recnums import harvest, harvest_native_xml
from pipeline import build_plan, execute, get_snapshot
from update_citations import handoff
from verify_citations import verify
from word_package import load_main, story_paragraphs


BASE = [
    ("中国信息通信研究院", 2020, ["中国信息通信研究院,", "中国人工智能产业发展联盟,"]),
    ("OECD", 2024, ["OECD,"]),
    ("Jearanaiwongkul", 2021, ["Jearanaiwongkul, K", "Smith, A"]),
    ("Reichstein", 2019, ["Reichstein, M", "Mahecha, M"]),
    ("Karniadakis", 2021, ["Karniadakis, G", "Lu, L"]),
    ("Aderele", 2025, ["Aderele, M", "Jones, A"]),
    ("Russell", 2021, ["Russell, S", "Norvig, P"]),
    ("OECD", 2019, ["OECD,"]),
    ("OECD", 2022, ["OECD,"]),
]
EXAMPLES = [
    "中国信息通信研究院和中国人工智能产业发展联盟（2020）",
    "OECD（2024）",
    "Jearanaiwongkul等（2021）",
    "（Reichstein et al., 2019; Karniadakis et al., 2021; Aderele et al., 2025）",
    "（Russell and Norvig, 2021）",
    "(OECD, 2019, 2022）",
]
EXTRA = [
    ("Smith", 2020, ["Smith, John"]),
    ("Smith", 2022, ["Smith, John", "Wang, Li"]),
    ("张三", 2020, ["张三", "李四"]),
    ("王某", 2020, ["王某", "张某"]),
    ("李某", 2022, ["李某", "刘某"]),
    ("IPCC", 2022, ["Intergovernmental Panel on Climate Change,"]),
    ("FAO", 2023, ["FAO,"]),
    ("van der Werf", 2010, ["van der Werf, John", "Liu, H"]),
    ("García-Márquez", 2021, ["García-Márquez, A"]),
]


def records(values=BASE):
    return [{"rec_num": n, "author": author, "authors": authors, "year": str(year),
             "library_id": "isolated-synthetic-db", "doi": f"10.0000/example.{n}",
             "title": f"Fixture title {n}"} for n, (author, year, authors) in enumerate(values, 1)]


def field(parent, rows, display):
    """Synthetic complex fields for exercising the verifier. Never used by production code."""
    root = etree.Element("EndNote")
    for row in rows:
        c = etree.SubElement(root, "Cite")
        for tag, value in [("RecNum", row["rec_num"]), ("Author", row["author"]), ("Year", row["year"])]:
            etree.SubElement(c, tag).text = str(value)
        r = etree.SubElement(c, "record")
        keys = etree.SubElement(r, "foreign-keys")
        etree.SubElement(keys, "key", {"app": "EN", "db-id": row["library_id"]}).text = str(row["rec_num"])
        authors = etree.SubElement(etree.SubElement(r, "contributors"), "authors")
        for a in row["authors"]:
            etree.SubElement(authors, "author").text = a
        etree.SubElement(etree.SubElement(r, "titles"), "title").text = row["title"]
        etree.SubElement(r, "electronic-resource-num").text = row["doi"]
    for kind, value in (("begin", ""), ("instruction", " ADDIN EN.CITE " + etree.tostring(root, encoding="unicode")),
                        ("separate", ""), ("display", display), ("end", "")):
        run = etree.SubElement(parent, W + "r")
        if kind == "instruction":
            etree.SubElement(run, W + "instrText").text = value
        elif kind == "display":
            etree.SubElement(run, W + "t").text = value
        else:
            etree.SubElement(run, W + "fldChar", {W + "fldCharType": kind})


def rewrite(src, dst, root):
    with ZipFile(src) as original, ZipFile(dst, "w") as out:
        for name in original.namelist():
            out.writestr(name, etree.tostring(root) if name == MAIN else original.read(name))


class PipelineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.src = self.root / "input.docx"
        self.dst = self.root / "test_pending.docx"
        self.snap = self.root / "snapshot.json"

    def snapshot(self, rows):
        if self.snap.exists():
            self.snap.unlink()
        payload = {"schema": 1, "group_scope": "operator_attested", "group": "Synthetic group",
                   "library_id": "isolated-synthetic-db", "count": len(rows), "records": rows,
                   "captured_at_utc": datetime.now(timezone.utc).isoformat()}
        write_json(self.snap, payload)
        return get_snapshot(self.snap, payload["library_id"], payload["group"])

    def save(self, texts):
        doc = Document()
        for text in texts:
            doc.add_paragraph(text)
        doc.save(self.src)

    def plan(self, rows, options=None):
        snapshot, sha = self.snapshot(rows)
        return build_plan(self.src.read_bytes(), snapshot, sha, "author-year", options or {})

    def test_six_examples_and_pending_roundtrip(self):
        self.save(EXAMPLES)
        plan = self.plan(records())
        self.assertEqual(plan["statuses"], {"MATCHED": 6})
        self.assertEqual(plan["matched_occurrences"], 9)
        self.assertEqual(plan["matched_distinct_records"], 9)
        self.assertIn("@@author-year", plan["positions"][0]["temporary"])
        self.assertIn("; OECD, 2022", plan["positions"][-1]["temporary"])
        source = self.src.read_bytes()
        result = execute(self.src, self.dst, plan, self.snap)
        self.assertEqual(result["state"], "PENDING_CWYW")
        self.assertTrue(result["pending_audit"]["integrity_pass"])
        self.assertFalse(verify(self.src, self.dst, plan)["pass"])
        self.assertEqual(self.src.read_bytes(), source)
        self.assertTrue(handoff(self.src, self.dst, plan, self.snap)["state"] == "READY_FOR_OPERATOR")
        with self.assertRaises(FileExistsError):
            execute(self.src, self.dst, plan, self.snap)

    def test_extended_author_and_punctuation_patterns(self):
        texts = [
            "Smith (2020)", "Smith（2020）", "Smith and Wang (2022)", "Smith & Wang (2022)",
            "张三和李四（2020）", "Smith et al. (2022)", "Smith等（2022）", "张三等（2020）",
            "(IPCC, 2022; FAO, 2023)", "（王某等，2020；李某等，2022）",
            "（Smith et al., 2022；王某等，2020）", "(van der Werf et al., 2010)",
            "García-Márquez (2021)", "(Smith, 2020)", "OECD (2019, 2022)",
            "(e.g., Smith et al., 2022)", "(Smith, 2020, p. 15)",
            "2020年，中国（1990–2020年）第3图", "Smith et al. (2020, 2022)",
        ]
        self.save(texts)
        plan = self.plan(records(BASE + EXTRA), {"author_aliases": {"ipcc": "Intergovernmental Panel on Climate Change"}})
        states = {p["paragraph"]: p["status"] for p in plan["positions"]}
        self.assertEqual([states[i] for i in range(14)], ["MATCHED"] * 14)
        self.assertEqual([states[i] for i in (14, 15, 16, 18)], ["UNSUPPORTED"] * 4)
        self.assertNotIn(17, states)

    def test_ambiguity_suffix_doi_missing_and_partial_group(self):
        rows = records(BASE + [
            ("Wang", 2020, ["Wang, Ya", "Li, Y", "Zhang, L"]),
            ("Wang", 2020, ["Wang, Yi", "Liu, Y", "Chen, L"]),
            ("Wang", 2020, ["Wang, Ya", "Li, Y"]),
            ("Wang", 2021, ["Wang, Ya", "Zhao, Y"]),
        ])
        self.save(["(Wang et al., 2020a, 2020b)", "(Wang, 2021; Unknown, 2020)",
                   "(Wang and Zhao, 2021)", "(Wagn, 2020)", "(OECD, 2019; Unknown, 2020)"])
        plan = self.plan(rows)
        self.assertEqual([p["status"] for p in plan["positions"]],
                         ["AMBIGUOUS", "NOT_FOUND", "MATCHED", "NOT_FOUND", "NOT_FOUND"])
        loc = plan["positions"][0]["id"]
        plan = self.plan(rows, {"evidence": {loc: {"1": {"doi": rows[-4]["doi"]},
                                                 "2": {"doi": rows[-3]["doi"]}}}})
        self.assertEqual(plan["positions"][0]["status"], "MATCHED")
        rows[-1]["authors"] = []
        self.assertEqual(self.plan(rows)["positions"][2]["status"], "LOW_CONFIDENCE")

    def test_local_splice_protects_complex_content_and_caption(self):
        d = Document()
        p = d.add_paragraph("证据😀")
        p.add_run("（OE")
        p.add_run("CD，2022）以及")
        p.add_run("x").font.superscript = True
        p = d.add_paragraph(style="Caption")
        p.add_run("图示（OECD，2022）")
        p = d.add_paragraph("(OE")
        p.add_run("CD, 2022)").italic = True
        p = d.add_paragraph("(OECD, 2022)")
        p._p.append(OxmlElement("w:hyperlink"))
        p = d.add_paragraph("(OECD, 2022)")
        p._p.append(OxmlElement("w:fldSimple"))
        d.add_paragraph("参考文献")
        d.add_paragraph("(OECD, 2022)")
        d.sections[0].header.paragraphs[0].text = "header"
        d.save(self.src)
        plan = self.plan(records())
        self.assertEqual(plan["statuses"], {"MATCHED": 2, "UNSUPPORTED": 4})
        self.assertEqual(len(plan["unsupported_stories"]), 1)
        result = execute(self.src, self.dst, plan, self.snap)
        self.assertTrue(result["pending_audit"]["integrity_pass"])
        self.assertIn("preexisting_bibliography_heading", handoff(self.src, self.dst, plan, self.snap)["blockers"])
        self.assertTrue(Document(self.dst).paragraphs[0].runs[-1].font.superscript)

    def test_table_mapping_skips_partial_merge_and_occupied(self):
        d = Document()
        t = d.add_table(rows=6, cols=3)
        for row, name in enumerate(("header", "exact", "partial", "empty", "merge", "occupied")):
            t.cell(row, 1).text = name
        t.cell(4, 1).merge(t.cell(4, 2))
        t.cell(5, 2).text = "existing"
        d.save(self.src)
        snapshot, sha = self.snapshot(records())
        opts = table_settings({"exact": ["R1", 8], "partial": [8, 99], "empty": [],
                               "occupied": [8]}, {"R1": 9}, 1, 2, 3, 1)
        plan = build_plan(docx_bytes(self.src), snapshot, sha, "table", opts)
        self.assertEqual([p["status"] for p in plan["positions"]],
                         ["MATCHED", "NOT_FOUND", "EMPTY_BY_DESIGN", "UNSUPPORTED", "UNSUPPORTED"])
        execute(self.src, self.dst, plan, self.snap)
        output = Document(self.dst).tables[0]
        self.assertEqual(output.cell(2, 2).text, "")
        self.assertEqual(output.cell(5, 2).text, "existing")
        self.assertIn("#9; OECD, 2019 #8", output.cell(1, 2).text)

    def test_dynamic_verification_counts_locations_and_identity(self):
        self.save(["(OECD, 2022)", "(OECD, 2022)", "outside"])
        plan = self.plan(records())
        root = load_main(docx_bytes(self.src))
        pars = story_paragraphs(root)
        for par in pars[:2]:
            par.remove(par[0])
            field(par, [records()[-1]], "(OECD, 2022)")
        rewrite(self.src, self.dst, root)
        report = verify(self.src, self.dst, plan)
        self.assertTrue(report["pass"], report)
        self.assertEqual(report["verified_occurrences"], 2)
        rescanned = self.plan(records())  # baseline comparison stays source-bound
        snapshot, sha = get_snapshot(self.snap, "isolated-synthetic-db", "Synthetic group")
        self.assertEqual(build_plan(docx_bytes(self.dst), snapshot, sha, "author-year", {})["statuses"],
                         {"ALREADY_CITED": 2})
        pars[1].clear()
        wrong = records()[-1] | {"library_id": "different-db"}
        field(pars[1], [wrong], "(OECD, 2022)")
        pars[2][0][0].text = "outside changed"
        rewrite(self.src, self.dst, root)
        failed = verify(self.src, self.dst, rescanned)
        self.assertFalse(failed["integrity_pass"])
        self.assertEqual(failed["verified_occurrences"], 1)
        self.assertIn("identity", failed["positions"][1]["error"])
        self.assertTrue(failed["noncitation_differences"])

    def test_harvest_identity_and_count(self):
        d = Document()
        field(d.add_paragraph()._p, records()[:2], "(Two records)")
        d.save(self.src)
        captured = harvest(self.src, "isolated-synthetic-db", "G", 2)
        self.assertEqual(captured["records"][0]["authors"], records()[0]["authors"])
        with self.assertRaisesRegex(ValueError, "count"):
            harvest(self.src, "isolated-synthetic-db", "G", 1)
        with self.assertRaisesRegex(ValueError, "identity"):
            harvest(self.src, "other", "G", 2)

    def test_native_xml_snapshot_checks_group_identity_and_count(self):
        exported = self.root / "group.xml"
        exported.write_text("""<xml><records>
          <record>
            <rec-number>42</rec-number>
            <foreign-keys><key app="EN" db-id="group-db-id">42</key></foreign-keys>
            <contributors><authors><author>Smith, A.</author><author>机构,</author></authors></contributors>
            <dates><year><style>2024</style></year></dates>
            <titles><title>A <style>formatted</style> title</title></titles>
            <electronic-resource-num>10.0000/test</electronic-resource-num>
          </record>
        </records></xml>""", encoding="utf-8")
        metadata = harvest_native_xml(exported, "group-db-id", "AI", 1)
        self.assertEqual(metadata["group"], "AI")
        self.assertEqual(metadata["native_xml_sha256"], digest(exported.read_bytes()))
        row = metadata["records"][0]
        self.assertEqual((row["rec_num"], row["author"], row["authors"], row["year"], row["title"]),
                         (42, "Smith", ["Smith, A.", "机构,"], "2024", "A formatted title"))
        with self.assertRaisesRegex(ValueError, "count mismatch"):
            harvest_native_xml(exported, "group-db-id", "AI", 2)
        with self.assertRaisesRegex(ValueError, "database ID"):
            harvest_native_xml(exported, "other-db-id", "AI", 1)

    def test_native_xml_rejects_unsafe_record_ids(self):
        exported = self.root / "bad.xml"
        good = '<record><rec-number>42</rec-number><foreign-keys><key app="EN" db-id="A">42</key></foreign-keys></record>'
        other = good.replace(">42<", ">43<").replace('db-id="A"', 'db-id="B"')
        for records, error in ((good + good, "duplicate"), (good.replace('db-id="A"', ""), "inconsistent"),
                               (good.replace(">42</key>", ">43</key>"), "inconsistent"),
                               (good + other, "database ID")):
            with self.subTest(error=error):
                exported.write_text(f"<xml><records>{records}</records></xml>", encoding="utf-8")
                with self.assertRaisesRegex(ValueError, error):
                    harvest_native_xml(exported, "A", "AI", 2)

    def test_changed_source_snapshot_plan_and_protection(self):
        self.save(["OECD（2024）"])
        plan = self.plan(records())
        bad = json.loads(json.dumps(plan))
        bad["positions"][0]["temporary"] = "{OECD, 2024 #999}"
        with self.assertRaisesRegex(ValueError, "Plan content"):
            execute(self.src, self.dst, bad, self.snap)
        with self.assertRaisesRegex(ValueError, "attestation"):
            get_snapshot(self.snap, "wrong", "Synthetic group")
        self.snap.write_bytes(self.snap.read_bytes() + b" ")
        with self.assertRaisesRegex(ValueError, "Snapshot fingerprint"):
            execute(self.src, self.dst, plan, self.snap)
        d = Document(self.src)
        d.settings.element.append(OxmlElement("w:trackRevisions"))
        d.save(self.src)
        with self.assertRaisesRegex(ValueError, "Source fingerprint"):
            execute(self.src, self.dst, plan, self.snap)
        protected = self.plan(records())
        with self.assertRaisesRegex(ValueError, "protection"):
            execute(self.src, self.dst, protected, self.snap)
        self.assertFalse(self.dst.exists())

    def test_preexisting_cross_run_temporary_and_dynamic_fields_block_handoff(self):
        d = Document()
        p = d.add_paragraph()
        p.add_run("{OECD, ")
        p.add_run("2019 #8}")
        d.add_paragraph("{Jones, 2010}")
        field(d.add_paragraph()._p, [records()[-1]], "(OECD, 2022)")
        d.add_paragraph("OECD（2024）")
        d.save(self.src)
        plan = self.plan(records())
        self.assertEqual(plan["update_blockers"], [
            "preexisting_endnote_field", "preexisting_temporary_citation"])
        execute(self.src, self.dst, plan, self.snap)
        self.assertEqual(handoff(self.src, self.dst, plan, self.snap)["state"], "BLOCKED")

    def test_narrative_does_not_replace_unknown_compound_surname(self):
        self.save(["de Smith (2020) found this.", "Unknown and Smith (2020) found that.",
                   "(e.g., (Smith, 2020))", " Smith (2020).", "王小五（2021）"])
        plan = self.plan(records(BASE + EXTRA))
        self.assertEqual([p["status"] for p in plan["positions"]],
                         ["LOW_CONFIDENCE", "LOW_CONFIDENCE", "UNSUPPORTED", "MATCHED", "LOW_CONFIDENCE"])

    def test_proof_annotations_and_punctuation_hint(self):
        doc = Document()
        p = doc.add_paragraph()
        opening = p.add_run("(")
        fonts = OxmlElement("w:rFonts")
        fonts.set(W + "hint", "eastAsia")
        opening._r.get_or_add_rPr().append(fonts)
        for text, kind in (("OECD", "spellStart"), (", 2022)", "spellEnd")):
            mark = OxmlElement("w:proofErr")
            mark.set(W + "type", kind)
            p._p.append(mark)
            p.add_run(text)
        p = doc.add_paragraph()
        mark = OxmlElement("w:proofErr")
        mark.set(W + "type", "gramStart")
        p._p.append(mark)
        p.add_run("Before (OECD, 2022)")
        mark = OxmlElement("w:proofErr")
        mark.set(W + "type", "gramEnd")
        p._p.append(mark)
        doc.save(self.src)
        plan = self.plan(records())
        self.assertEqual([p["status"] for p in plan["positions"]], ["MATCHED", "UNSUPPORTED"])
        execute(self.src, self.dst, plan, self.snap)
        self.assertEqual(Document(self.dst).paragraphs[0].text, "{OECD, 2022 #9}")

    def test_preexisting_braces_without_record_number_block_handoff(self):
        self.save(["{Jones, 2010}", "(OECD, 2022)"])
        plan = self.plan(records())
        execute(self.src, self.dst, plan, self.snap)
        self.assertEqual(handoff(self.src, self.dst, plan, self.snap)["blockers"],
                         ["preexisting_temporary_citation"])

    @unittest.skipUnless(importlib.util.find_spec("win32file"), "Windows file sharing test")
    def test_exclusively_locked_source_cannot_create_output(self):
        import win32con
        import win32file
        self.save(["OECD（2024）"])
        plan = self.plan(records())
        handle = win32file.CreateFile(str(self.src), win32con.GENERIC_READ, 0,
                                      None, win32con.OPEN_EXISTING, 0, None)
        try:
            with self.assertRaises(PermissionError):
                execute(self.src, self.dst, plan, self.snap)
            self.assertFalse(self.dst.exists())
        finally:
            handle.Close()

    def test_two_positions_in_one_paragraph_are_checked_individually(self):
        self.save(["(OECD, 2022) supports (OECD, 2022)."])
        plan = self.plan(records())
        root = load_main(docx_bytes(self.src))
        par = story_paragraphs(root)[0]
        par.remove(par[0])
        field(par, [records()[-1]], "(OECD, 2022)")
        etree.SubElement(etree.SubElement(par, W + "r"), W + "t").text = " supports "
        field(par, [records()[-1]], "(OECD, 2022)")
        etree.SubElement(etree.SubElement(par, W + "r"), W + "t").text = "."
        rewrite(self.src, self.dst, root)
        self.assertTrue(verify(self.src, self.dst, plan)["pass"])
        par[-3][0].text = "(Different author, 2022)"
        rewrite(self.src, self.dst, root)
        result = verify(self.src, self.dst, plan)
        self.assertFalse(result["integrity_pass"])
        self.assertEqual(result["verified_dynamic_fields"], 1)


if __name__ == "__main__":
    unittest.main()
