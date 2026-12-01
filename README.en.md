# endnote-word-citations

**Give the literature review your AI just wrote real EndNote citations.**

An AI-agent skill (WorkBuddy / Codex / Claude Code) that converts author–year text or empty table cells in a Word document into **EndNote Cite While You Write fields**, then verifies every position independently. The source document stays read-only; the EndNote library is never modified.

[中文版](README.md)

---

## The problem it solves

Writing a literature review with an AI is no longer the hard part. The citation chain is:

```
AI writes (Smith et al., 2020)   →  plain text, not a citation
Before submission: convert        →  40 positions, 40 manual clicks
Change journal style              →  start over
```

This skill splits the chain in two, each handled by whatever does it best:

| Stage | Done by | Output |
|---|---|---|
| Collect references, produce RIS / EndNote XML | AI and search tools | records importable into EndNote |
| Turn records into live Word citations | this skill | `*_pending.docx` + plan + verification report |

**RIS/ENW only moves bibliography data into a library. It does not put citations into a document.** The latter requires binding Word fields to specific library records. That is what this skill handles.

---

## Two citation modes

### Mode 1 — author–year replacement

For positions where author–year text **already exists** — body paragraphs, plain tables, figure and table captions:

```text
Before:  ... consistent with earlier work (Smith et al., 2020; FAO, 2021).
After:   ... consistent with earlier work (Smith et al., 2020; FAO, 2021).   ← now an EN.CITE field
```

- Narrative (`Smith et al. (2020) reported ...`) and parenthetical forms
- Multi-reference groups, bilingual and full-width punctuation, same author across years
- Ambiguity resolved by supplying DOI or full title through `--evidence`
- Alias mapping: `--author-aliases '{"IPCC":"Intergovernmental Panel on Climate Change"}'`

### Mode 2 — table mapping

For **empty cells**, written from an explicit item-to-reference mapping:

```json
{"Straw return": ["R01", 123], "No reference": []}
```

- Table number, match column, target column and skipped rows are configurable
- An empty list `[]` marks a row that intentionally has no reference (reported separately, not counted as failure)
- Missing columns, merged cells, or pre-filled targets are skipped and reported, never forced

Both modes share the same prerequisite and handoff: an operator-confirmed EndNote Group snapshot, plus an isolated Word copy.

---

## Workflow

### Step 1 — build a snapshot (three routes, in priority order)

**A. Native EndNote XML export (preferred)**

Select the target Group in EndNote, confirm the status bar shows the whole group (e.g. `Showing 113 of 113 references in Group`), then `File → Export`, save as type **XML**, clear "Export Selected References".

```powershell
python scripts/harvest_recnums.py --inspect --native-xml group.xml
python scripts/harvest_recnums.py --native-xml group.xml --library-id DB_ID --group GROUP --expected-count 113 --confirm-entire-group --out snapshot.json
```

The snapshot records the XML hash, database ID, record numbers and bibliographic data. The script stops on count mismatch, duplicate record numbers, key conflicts or mixed databases.

**B. Word collection document (fallback)**

When native XML is unavailable or its identity cannot be verified, insert the whole Group into a blank Word document using EndNote's **Insert Selected Citation(s)** and save it as `scratch.docx`:

```powershell
python scripts/harvest_recnums.py --inspect --scratch scratch.docx
python scripts/harvest_recnums.py --scratch scratch.docx --library-id DB_ID --group GROUP --expected-count 42 --confirm-entire-group --out snapshot.json
```

**C. RIS files (supporting evidence only)**

RIS supplies DOI, full title and version information used during matching. **Record numbers and database IDs must come from A or B** — RIS carries no EndNote `RecNum` and cannot establish identity on its own.

### Step 2 — generate a plan (dry run, nothing written)

```powershell
# author–year mode
python scripts/run_pipeline.py dry-run --src input.docx --snapshot snapshot.json --library-id DB_ID --group GROUP --out citation_plan.json

# table mapping mode
python scripts/fill_docx.py --src input.docx --mapping mapping.json --recnums snapshot.json --aliases aliases.json --library-id DB_ID --group GROUP --table 1 --match-col 2 --target-col 3 --skip-rows 1 --dry-run --report table_plan.json
```

Per position the report gives: original text, paragraph index, character offset, context, status, candidates, evidence and the planned temporary citation.

### Step 3 — review the plan

Watch four statuses: `UNRESOLVED`, `AMBIGUOUS`, `NOT_FOUND`, `UNSUPPORTED` (complex runs, special regions, citations with page numbers). **A citation group is replaced only when every reference in it matches**; anything else is preserved verbatim.

### Step 4 — apply and hand off

```powershell
python scripts/run_pipeline.py apply --src input.docx --snapshot snapshot.json --plan citation_plan.json --dst input_pending.docx --out apply_report.json
python scripts/update_citations.py --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out handoff.json
```

Apply verifies source and snapshot SHA-256, regenerates and compares the plan, then writes the copy. The copy still contains **temporary citations** at this point.

`READY_FOR_OPERATOR` means local review passed. From there the **operator** clicks **Update Citations and Bibliography** once in Word. This skill does not press it for you.

### Step 5 — independent verification

```powershell
python scripts/run_pipeline.py verify --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out verify_report.json
```

The report separates `integrity_pass` (planned positions and structure) from `pass` (plan coverage, protection conditions and live fields together), and reports verified positions and occurrence counts. Also inspect `unresolved`, `update_blockers`, `unsupported_stories` and `changed_package_parts`.

```powershell
python scripts/run_pipeline.py verify --pending ...   # audit temporary citations only
```

Exit codes: `0` pass; `1` independent verification found failures; `2` input, identity or handoff conditions unmet.

---

## Safety boundaries

Hard constraints, stated in the skill and here:

1. The source Word file is **read-only**. All writes go to a new `*_pending.docx`; same-name targets are opened with exclusive-create semantics.
2. The EndNote library, its records, Group membership, application settings and output style are **never modified**.
3. `.enl` and `.Data` are never parsed or written. Metadata comes only from EndNote's own export or from CWYW fields.
4. Update is never pressed and Groups are never selected programmatically. Actions requiring UI identity confirmation belong to the operator.
5. Dialogs are never auto-dismissed. A library conflict, a lock, or an unknown dialog halts the run at the current state.
6. Pre-existing dynamic citations, temporary citations and reference headings block the normal handoff — they are reported, not overwritten.

---

## Verification status

Stated plainly so you can judge trustworthiness.

| Layer | Result |
|---|---|
| Regression suite (16 cases) | Pass. Narrative / parenthetical / grouped citations, bilingual and full-width punctuation, same author across years, same-year DOI disambiguation, cross-library RecNum, runs split across boundaries, merged table cells, hyperlinks, super/subscripts, pre-existing fields, re-runs, locked files, plan tampering |
| Native XML harvesting | Measured on two complete groups, 102 and 113 records |
| Real EndNote X9 CWYW | Measured: normal update, narrative, parenthetical, grouped citations and bibliography, with **90 dynamic citations** verified position by position |
| Existing real CWYW document | 18 distinct records extracted read-only from the same database ID |
| Microsoft Word 16.0 | Re-opened read-only in a separate instance; copy hash unchanged after closing |

Tested on **Windows + EndNote X9 + Word 16.0**. EndNote 20/21 and Word 365 are expected to work but are not recorded version by version.

---

## Known limitations

- **CWYW is not automated.** Update and Group selection are performed by the operator. This is a safety trade-off, not a capability gap.
- **Headers, footers, footnotes, endnotes, comments and text boxes** are only reported or skipped.
- **Complex bibliography layouts, encapsulated fields, and custom Word parts** trigger manual review.
- **Chinese year parentheses** without sufficient author evidence are flagged for review.
- **Reliable conversion of page numbers and prefixes/suffixes** is not enabled.
- **Automatic batching of large groups** is not enabled.
- All runs **preserve the document's existing compatibility mode**; no format upgrade is performed.

---

## Installation

### WorkBuddy

```powershell
Expand-Archive endnote-word-citations.zip -DestinationPath "$HOME\.workbuddy\skills"
```

### Codex CLI

```powershell
Copy-Item -Recurse "$HOME\.workbuddy\skills\endnote-word-citations" "$HOME\.codex\skills\endnote-word-citations"
```

Then register the trigger conditions from `codex-integration.md` in `~/.codex/AGENTS.md`. See [codex-integration.md](codex-integration.md) (Chinese).

### Dependencies

```powershell
python -m pip install lxml
python -m pip install pywin32        # probe_env.py only
python -m pip install python-docx    # regression tests only
```

Python 3.9+.

---

## Layout

```
endnote-word-citations/
├── SKILL.md                    Entry point: scope, constraints, phase overview
├── codex-integration.md        Per-stage commands and parameters (Chinese)
├── references/
│   ├── field-format.md         EN.CITE / EN.REFLIST structure, temporary syntax
│   └── troubleshooting.md      Stop conditions, validation log, design trade-offs
├── scripts/
│   ├── enw_common.py           Shared: OOXML IO, field parsing, digests
│   ├── word_package.py         Package-level read/write and structure audit
│   ├── harvest_recnums.py      Snapshot: native XML or scratch fields
│   ├── author_year.py          Author–year scanning and resolution
│   ├── pipeline.py             Plan, apply, verify
│   ├── run_pipeline.py         CLI entry point for pipeline
│   ├── fill_docx.py            Table mapping
│   ├── update_citations.py     Handoff check
│   ├── verify_citations.py     Independent verification
│   └── probe_env.py            Environment observation (read-only)
└── tests/
    └── test_pipeline.py        16 regression cases
```

```powershell
python -B -m unittest discover -s tests -v
```

---

## When to use / when not to

**Use it** for bulk conversion of in-text citations in papers, reports and reviews; for table-based "item → reference" matrices; when you need to keep EndNote's dynamic links so that a style change re-flows everything.

**Do not use it** when you only need a static reference list, when the references are not yet in an EndNote library, or when you need the entire CWYW cycle to run unattended.

---

## License

MIT. See [LICENSE](LICENSE).

---

## Related skills

`format-academic-docx` (typesetting normalisation), `audit-academic-docx-crossrefs` (cross-reference audit), `literature-sharing` (journal-club documents), `bilingual-web-docx` (bilingual documentation).
