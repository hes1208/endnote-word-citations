# endnote-word-citations

**Language / 语言:** [中文](#中文) ｜ **English** ｜ [Full Chinese README →](README.md)

**Give the literature review your AI just wrote real EndNote citations.**

An AI-agent skill (WorkBuddy / Codex / Claude Code) that converts author–year text or empty table cells in a Word document into **EndNote Cite While You Write fields**, then verifies every position independently. The source document stays read-only; the EndNote library is never modified.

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

---

# 中文

**语言 / Language:** **中文** ｜ [English](#endnote-word-citations) ｜ [完整中文版 / Full Chinese README →](README.md)

**让 AI 写完的文献综述，拥有真正的 EndNote 动态引用。**

一个面向 AI 编程助手的技能包：把 Word 文档里的作者–年份文本或空白表格单元格，批量转换为 EndNote Cite While You Write 动态字段，并逐位置核验转换结果。源文件只读，EndNote 文献库全程不被改动。

### 它解决什么问题

让 AI 写综述不难，难的是引用链：AI 写出 `(Smith et al., 2020)` 只是纯文本；投稿前要把 40 处换成 EndNote 域，换期刊样式还要全部重来。

本技能把这条链拆成两段：AI 负责搜集文献并导出 RIS 或 EndNote XML；本技能负责把记录变成 Word 里的动态引用。

**RIS / ENW 只解决"文献进库"，不解决"引用进文"。** 后者需要把 Word 字段与库记录做身份绑定。

### 两种引用模式

| | 模式一：作者–年份替换 | 模式二：表格映射 |
|---|---|---|
| 对象 | 正文、普通表格、题注中已存在的 `(Smith et al., 2020)` 文本 | 空白单元格，按"条目 → 文献"显式映射 |
| 定位 | 按作者与年份在快照中匹配；歧义时用 `--evidence` 传 DOI 或完整标题 | `mapping.json` 直接指定标签或 RecNum |
| 命令 | `run_pipeline.py dry-run` → `apply` | `fill_docx.py --dry-run` → `run_pipeline.py apply` |

### 工作流

1. **建立快照** —— EndNote 原生 XML 导出整组（首选），或用含真实 CWYW 字段的 Word 采集文档；RIS 仅提供 DOI 与题名证据，不含 `RecNum`。
2. **生成计划** —— dry-run，不写文档；逐位置给出状态、候选与拟用引文。
3. **审核** —— 仅当整组引用全部匹配时才替换。
4. **应用与交接** —— 生成含临时引文的 `*_pending.docx`，状态置为 `READY_FOR_OPERATOR`。
5. **独立核验** —— 检查位置、动态字段、保护条件与非引用内容。

### 安全边界

源 DOCX 只读，写入只落到新路径。EndNote 库、Group 成员、设置与输出样式不改。不解析 `.enl` 与 `.Data`。不代按 Update，不代选 Group。弹窗不自动处理。

### 验证状态

16 个回归测试通过。原生 XML 采集实测两个完整分组（102 与 113 条）。EndNote X9 真实 CWYW 实测，逐位置核对 90 处动态引用。环境为 Windows + EndNote X9 + Word 16.0。

### 已知限制

不自动执行 CWYW（安全取舍）。页眉、页脚、脚注、尾注、批注、文本框只报告或跳过。复杂参考文献布局与中文年份括号可能需人工复核。

### 安装

```powershell
python -m pip install lxml
Copy-Item -Recurse endnote-word-citations "$HOME\.workbuddy\skills\endnote-word-citations"
```

Python 3.9+。`pywin32` 仅 `probe_env.py` 需要；`python-docx` 仅回归测试需要。

**完整中文文档见 [README.md](README.md)** —— 含完整命令参考、文件结构与设计取舍。
