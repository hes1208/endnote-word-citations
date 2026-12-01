# endnote-word-citations

**语言 / Language:** **中文** ｜ [English](#english) ｜ [完整英文版 / Full English README →](README.en.md)

**让 AI 写完的文献综述，拥有真正的 EndNote 动态引用。**

一个面向 AI 编程助手（WorkBuddy / Codex / Claude Code 等）的技能包：把 Word 文档里的作者–年份文本或空白表格单元格，批量转换为 **EndNote Cite While You Write 动态字段**，并逐位置核验转换结果。源文件只读，EndNote 文献库全程不被改动。

---

## 它解决什么问题

让 AI 写文献综述，今天已经不难。难的是**引用链**：

```
AI 写出正文 (Smith et al., 2020)  →  这是纯文本，不是引用
投稿前要换成 EndNote 域            →  40 处引用，手工点 40 次
换期刊样式                          →  全部重来
```

本技能的做法是把这条链拆成两段，各交给最擅长的一方：

| 阶段 | 由谁完成 | 产出 |
|---|---|---|
| 搜集文献、写入 RIS / EndNote XML | AI 与检索工具 | 可导入 EndNote 的文献记录 |
| 把记录变成 Word 里的动态引用 | 本技能 | `*_pending.docx` + 计划报告 + 验证报告 |

**RIS / ENW 只解决"文献进库"，不解决"引用进文"。** 前者是书目数据的搬运，后者需要 Word 字段与库记录之间的身份绑定。本技能处理的是后者。

---

## 两种引用模式

### 模式一：作者–年份替换

处理**已存在**作者–年份文本的位置——正文段落、普通表格、图表题注：

```text
原文：  ... 与已有研究一致 (Smith et al., 2020; FAO, 2021)。
输出：  ... 与已有研究一致 (Smith et al., 2020; FAO, 2021)。   ← 已是 EN.CITE 域
```

- 支持叙述式 `Smith et al. (2020) reported ...` 与括号式 `(Smith et al., 2020)`
- 支持组合引文、双语与全角标点、同作者多年份
- 作者同年歧义时，用 `--evidence` 传入 DOI 或完整标题缩小候选
- 别名可配置：`--author-aliases '{"IPCC":"Intergovernmental Panel on Climate Change"}'`

### 模式二：表格映射

处理**空白单元格**——按显式的"条目 → 文献"映射写入：

```json
{"Straw return": ["R01", 123], "No reference": []}
```

- 表格号、匹配列、目标列、跳过行数均可指定
- 空列表 `[]` 表示该行按设计无引用（报告中单列，不算失败）
- 缺列、合并单元格、目标已有内容 → 跳过并报告，不强行写入

两种模式共用同一套前置与交接：一个经操作人确认的 EndNote Group 快照，加上一个隔离的 Word 副本。

---

## 工作流

### 第 1 步 · 建立快照（三条途径，按优先级）

**A. EndNote 原生 XML 导出（首选）**

在 EndNote 中选中目标 Group，核对状态栏显示整组（如 `Showing 113 of 113 references in Group`），然后 `File → Export`，保存类型选 **XML**，清除 "Export Selected References"。

```powershell
python scripts/harvest_recnums.py --inspect --native-xml group.xml
python scripts/harvest_recnums.py --native-xml group.xml --library-id DB_ID --group GROUP --expected-count 113 --confirm-entire-group --out snapshot.json
```

快照记录 XML 哈希、库标识、记录号与书目信息。数量不符、记录号重复、键值冲突、混合库时脚本停止。

**B. Word 采集文档（备用）**

原生 XML 不可得或身份无法核验时，在空白 Word 文档中用 EndNote 的 **Insert Selected Citation(s)** 插入整组，保存为 `scratch.docx`：

```powershell
python scripts/harvest_recnums.py --inspect --scratch scratch.docx
python scripts/harvest_recnums.py --scratch scratch.docx --library-id DB_ID --group GROUP --expected-count 42 --confirm-entire-group --out snapshot.json
```

**C. RIS 文件（辅助证据，不可单独使用）**

RIS 提供 DOI、完整题名与版本信息，用于匹配阶段补证。**记录号与库标识必须来自 A 或 B**——RIS 里没有 EndNote 的 `RecNum`，无法独立建立身份。

### 第 2 步 · 生成计划（dry-run，不写文档）

```powershell
# 作者–年份模式
python scripts/run_pipeline.py dry-run --src input.docx --snapshot snapshot.json --library-id DB_ID --group GROUP --out citation_plan.json

# 表格映射模式
python scripts/fill_docx.py --src input.docx --mapping mapping.json --recnums snapshot.json --aliases aliases.json --library-id DB_ID --group GROUP --table 1 --match-col 2 --target-col 3 --skip-rows 1 --dry-run --report table_plan.json
```

报告逐位置给出：原文、段落索引、字符偏移、上下文、处理状态、候选记录、证据、拟用临时引文。

### 第 3 步 · 审核计划

关注四类状态：`UNRESOLVED`（无匹配）、`AMBIGUOUS`（多候选）、`NOT_FOUND`、`UNSUPPORTED`（复杂 Run、特殊区域、带页码的引用等）。**只有整组引用全部匹配时才替换该组**，其余原样保留。

### 第 4 步 · 应用并交接

```powershell
python scripts/run_pipeline.py apply --src input.docx --snapshot snapshot.json --plan citation_plan.json --dst input_pending.docx --out apply_report.json
python scripts/update_citations.py --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out handoff.json
```

应用阶段会核对源文件与快照的 SHA-256，重新生成并比对计划，然后写出副本。副本此刻仍含**临时引文**。

`READY_FOR_OPERATOR` 表示本地审核通过。此后由**操作人**在 Word 中手工点一次 **Update Citations and Bibliography**——本技能不代按。

### 第 5 步 · 独立核验

```powershell
python scripts/run_pipeline.py verify --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out verify_report.json
```

报告区分 `integrity_pass`（已计划位置与结构）与 `pass`（计划覆盖、保护条件、动态引用同时通过），并给出核验位置数与出现次数。另需查看 `unresolved`、`update_blockers`、`unsupported_stories`、`changed_package_parts`。

```powershell
python scripts/run_pipeline.py verify --pending ...   # 仅审计临时引文与非引用内容
```

退出码：`0` 通过；`1` 独立核验发现未通过项；`2` 输入、身份或交接条件不满足。

---

## 安全边界

这些是硬约束，写在技能里，也写在这里：

1. 源 Word 文件**只读**。所有写入都落到新的 `*_pending.docx`；同名文件以独占创建方式打开，不覆盖。
2. EndNote 库、记录、Group 成员关系、应用设置与输出样式**全程不改**。
3. 不解析、不修改 `.enl` 与 `.Data`。元数据只经由 EndNote 自身的导出或 CWYW 字段获得。
4. 不代按 Update，不代选 Group。涉及 UI 身份确认的动作留给操作人。
5. 弹窗不自动处理。遇到库冲突、锁定、未知对话框即停在当前状态。
6. 已有动态引文、临时引文、参考文献标题会阻止常规交接，只报告不覆盖。

---

## 验证状态

诚实标注，便于判断可信度。

| 验证层 | 结果 |
|---|---|
| 回归测试（16 例） | 通过。覆盖叙述式/括号式/组合引文、双语与全角标点、同作者多年份、同年 DOI 消歧、跨库 RecNum、跨 Run、表格合并、超链接、上下标、原有字段、重跑、锁定文件、计划篡改 |
| 原生 XML 采集 | 实测两个完整分组，分别 102 与 113 条记录 |
| EndNote X9 真实 CWYW | 实测正常更新、叙述式、括号式、组合引文与参考文献表，逐位置核对 **90 处动态引用** |
| 既有真实 CWYW 文件 | 只读提取出同一数据库 ID 的 18 条不同记录 |
| Microsoft Word 16.0 | 独立实例只读复核，关闭后副本哈希一致 |

测试环境：**Windows + EndNote X9 + Word 16.0**。EndNote 20/21 与 Word 365 预期兼容，但未逐版本记录。

---

## 已知限制

- **不自动执行 CWYW**。Update 与 Group 选择必须由操作人完成。这是安全取舍，不是能力缺口。
- **页眉、页脚、脚注、尾注、批注、文本框**只报告范围或跳过，不在本次支持范围。
- **复杂参考文献布局、封装字段、Word 新增自定义部件**会触发人工复核。
- **中文年份括号**缺少足够作者证据时会标记为需人工复核。
- **页码与前后缀**的可靠转换未启用。
- **大 Group 自动分批**未启用。
- 所有运行**保留原兼容模式**，不做格式升级。

---

## 安装

### WorkBuddy

```powershell
# 解压到用户技能目录
Expand-Archive endnote-word-citations.zip -DestinationPath "$HOME\.workbuddy\skills"
```

### Codex CLI

```powershell
Copy-Item -Recurse "$HOME\.workbuddy\skills\endnote-word-citations" "$HOME\.codex\skills\endnote-word-citations"
```

然后把 `codex-integration.md` 的触发条件登记到 `~/.codex/AGENTS.md`。详见 [codex-integration.md](codex-integration.md)。

### 依赖

```powershell
python -m pip install lxml
python -m pip install pywin32        # 仅 probe_env.py 需要
python -m pip install python-docx    # 仅回归测试需要
```

Python 3.9+。

---

## 文件结构

```
endnote-word-citations/
├── SKILL.md                    技能入口：适用条件、约束、阶段概览
├── codex-integration.md        各阶段命令与参数说明（中文）
├── references/
│   ├── field-format.md         EN.CITE / EN.REFLIST 结构、临时引文语法
│   └── troubleshooting.md      停止条件、验证记录、设计取舍
├── scripts/
│   ├── enw_common.py           共享：OOXML 读写、域解析、摘要
│   ├── word_package.py         DOCX 包级读写与结构审核
│   ├── harvest_recnums.py      快照采集：原生 XML / scratch 字段
│   ├── author_year.py          作者–年份扫描与解析
│   ├── pipeline.py             计划生成、应用、核验
│   ├── run_pipeline.py         pipeline 的命令行入口
│   ├── fill_docx.py            表格映射
│   ├── update_citations.py     交接检查
│   ├── verify_citations.py     独立核验
│   └── probe_env.py            环境观察（只读）
└── tests/
    └── test_pipeline.py        16 个回归测试
```

```powershell
python -B -m unittest discover -s tests -v
```

---

## 适用与不适用

**适用**：论文、报告、综述的正文引用批量转换；表格化的"技术 → 文献"对照表；需要保留 EndNote 动态链接以便换样式重排。

**不适用**：只需要一份静态参考文献列表；文献尚未进入 EndNote 库；需要自动完成全部 CWYW 步骤且无人值守。

---

## 许可

MIT License。见 [LICENSE](LICENSE)。

---

## 相关技能

同系列的其他 AI 技能：`format-academic-docx`（格式统一）、`audit-academic-docx-crossrefs`（交叉引用核查）、`literature-sharing`（文献分享稿）、`bilingual-web-docx`（网页文档双语化）。

---

# English

**Language / 语言:** [中文](#endnote-word-citations) ｜ **English** ｜ [Full Chinese README →](README.md)

**Give the literature review your AI just wrote real EndNote citations.**

An AI-agent skill (WorkBuddy / Codex / Claude Code) that converts author–year text or empty table cells in a Word document into **EndNote Cite While You Write fields**, then verifies every position independently. The source document stays read-only; the EndNote library is never modified.

### What it solves

Writing a literature review with an AI is easy. The citation chain is not:

```
AI writes (Smith et al., 2020)   →  plain text, not a citation
Before submission                →  40 positions, 40 manual clicks
Change journal style             →  start over
```

The skill splits the chain in two: the AI collects references and exports them as RIS or EndNote XML; this skill turns those records into live citations in Word.

**RIS/ENW only moves bibliography data into a library — it does not put citations into a document.** That second step requires binding Word fields to specific library records.

### Two citation modes

| | Mode 1 — author–year replacement | Mode 2 — table mapping |
|---|---|---|
| Target | Existing `(Smith et al., 2020)` text in body paragraphs, plain tables, captions | Empty table cells, from an explicit item-to-reference mapping |
| Positioning | Author + year matched against the snapshot; DOI or full title narrows ambiguity via `--evidence` | `mapping.json` specifies labels or RecNum directly |
| Commands | `run_pipeline.py dry-run` → `apply` | `fill_docx.py --dry-run` → `run_pipeline.py apply` |

### Workflow

1. **Snapshot** — EndNote native XML export of the whole Group (preferred), or a scratch Word document with genuine CWYW fields. RIS supplies DOI and title evidence only; it carries no `RecNum`.
2. **Plan** — dry run, nothing written; per-position report with status, candidates and planned citation.
3. **Review** — a citation group is replaced only when every reference in it matches.
4. **Apply & hand off** — writes `*_pending.docx` with temporary citations, then `READY_FOR_OPERATOR`.
5. **Verify** — independent check of positions, dynamic fields, protection conditions and non-citation content.

### Safety boundaries

Source DOCX is read-only; all writes go to a new path. The EndNote library, Group membership, settings and output style are never modified. `.enl` and `.Data` are never parsed. Update is never pressed and Groups are never selected programmatically — those belong to the operator. Dialogs are never auto-dismissed.

### Verification status

16 regression cases pass. Native XML harvesting measured on two complete groups (102 and 113 records). Real EndNote X9 CWYW measured with **90 dynamic citations** verified position by position. Tested on Windows + EndNote X9 + Word 16.0; EndNote 20/21 and Word 365 are expected to work but not recorded version by version.

### Known limitations

CWYW itself is not automated (deliberate trade-off). Headers, footers, footnotes, endnotes, comments and text boxes are reported or skipped only. Complex bibliography layouts and Chinese year parentheses may require manual review.

### Install

```powershell
python -m pip install lxml
Copy-Item -Recurse endnote-word-citations "$HOME\.workbuddy\skills\endnote-word-citations"
```

Python 3.9+. `pywin32` only for `probe_env.py`; `python-docx` only for the regression tests.

**Full documentation in English: [README.en.md](README.en.md)** — including complete command reference, file layout and design trade-offs.
