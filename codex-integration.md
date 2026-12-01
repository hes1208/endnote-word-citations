# EndNote–Word 调用说明

离线脚本需要 Python 3.9+ 和 `lxml`。观察 Windows 窗口的 `probe_env.py` 额外使用 `pywin32`。回归测试使用 `python-docx`。从技能目录运行以下命令，路径和数据库 ID 均使用本次任务的值。

## 1. 从指定 Group 获取快照

### 首选 EndNote 原生 XML 导出

1. 打开目标文献库并点选指定 Group。核对状态栏显示的是整个分组，例如 `Showing 113 of 113 references in Group`，记录实际条数。分组新增、删除或变更记录后，重新导出并生成计划。
2. 选择 **File → Export**，将 **Save as type** 设为 **XML (*.xml)**，清除 **Export Selected References**，以导出当前分组列表。输出样式下拉框与 XML 格式无关，即使显示 `RefMan (RIS) Export`，文件仍按保存类型生成。使用新的本地临时路径。 [Clarivate 的 Windows XML 导出说明](https://docs.endnote.com/docs/endnote/2025/windows/v1/content/15independentbibs_export/exporting_to_endnote_xml.htm)
3. 运行以下命令。将快照的库标识与此前通过真实 CWYW 核对过的同一库比较。首次处理该库时，可以在独立 Word 测试文档中插入一条确定的记录，分别核对它的 `db-id`、记录号及题名。

~~~powershell
python scripts/harvest_recnums.py --inspect --native-xml group.xml
python scripts/harvest_recnums.py --native-xml group.xml --library-id DB_ID --group GROUP --expected-count 113 --confirm-entire-group --out snapshot.json
~~~

用 UI 独立观察的总数填写 `--expected-count`。快照同时记录 XML 哈希、库标识、记录号和匹配所需的书目信息。脚本在数量不符、重复记录号、缺少身份键、键值冲突或混合库时停止。操作人负责确认 Group 及筛选状态。RIS 可以提供 DOI、完整题名和版本证据，记录号和库标识以经核验的原生 XML 或 CWYW 字段为准。XML 可能带有摘要及备注，存放在本地临时路径即可。

### 备用路线用独立 Word 采集文档

原生 XML 无法取得或不能核验身份时，使用正常 CWYW 采集。新建空白 Word 测试文档，核对窗口和文件路径，选中该 Group 的记录，使用 **Insert Selected Citation(s)**，将真实引用字段保存到 `scratch.docx`。遇到库冲突、锁定、未知弹窗或 UI 身份无法确认时停止。

~~~powershell
python scripts/probe_env.py --out probe.json
python scripts/harvest_recnums.py --inspect --scratch scratch.docx
python scripts/harvest_recnums.py --scratch scratch.docx --library-id DB_ID --group GROUP --expected-count 42 --confirm-entire-group --out snapshot.json
~~~

`--inspect` 列出字段包含的库 ID 和不同记录数。大型分组优先走原生 XML，以减少在 Word 中批量生成和保存采集字段的负担。

## 2. 作者–年份模式

~~~powershell
python scripts/run_pipeline.py dry-run --src input.docx --snapshot snapshot.json --library-id DB_ID --group GROUP --out citation_plan.json
python scripts/run_pipeline.py apply --src input.docx --snapshot snapshot.json --plan citation_plan.json --dst input_pending.docx --out apply_report.json
~~~

约定 `--author-aliases` 接收经过核实的别名到全名映射，比如 `{"IPCC":"Intergovernmental Panel on Climate Change"}`。遇到同年后缀或作者同年歧义，可用 Word 原有参考文献或用户确认的 DOI、完整标题补证。先看 dry-run 的位置 ID，再传 `--evidence`，例如 `{"p15:4-23":{"1":{"doi":"10.1234/example"}}}`。内层键是引用组中从 1 开始的篇次。补证后生成新的计划。相同作者及年份的多个候选均保留在诊断报告。证据只缩小原有候选，不能绕过作者顺序或年份一致性。

报告逐位置给出原文、段落索引、字符偏移、上下文、处理状态、候选、证据、拟用临时引文和记录元数据。应用阶段检查源文件和快照的 SHA-256，重新生成并比较计划，再生成副本。暂存副本仍包含临时引文。

## 3. 表格映射模式

~~~powershell
python scripts/fill_docx.py --src input.docx --mapping mapping.json --recnums snapshot.json --aliases aliases.json --library-id DB_ID --group GROUP --table 1 --match-col 2 --target-col 3 --skip-rows 1 --dry-run --report table_plan.json
python scripts/run_pipeline.py apply --src input.docx --snapshot snapshot.json --plan table_plan.json --dst input_pending.docx --out apply_report.json
~~~

`mapping.json` 示例为 `{"Straw return":["R01",123],"No reference":[]}`，`aliases.json` 示例为 `{"R01":456}`。表格和列从 1 开始。空列表表示该行按设计无引用。缺标签、合并或缺列、目标已有内容等均跳过并报告。兼容旧参数 `--no-convert`，所有运行都保留原兼容模式。旧报告及没有库和 Group 完整性信息的 RecNum 清单需重新采集。

## 4. CWYW 交接与核验

~~~powershell
python scripts/update_citations.py --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out handoff.json
python scripts/run_pipeline.py verify --src input.docx --doc input_pending.docx --snapshot snapshot.json --plan citation_plan.json --out verify_report.json
~~~

`READY_FOR_OPERATOR` 表示本地审核通过并可以交接。操作人再次核对 Word 副本的完整路径、EndNote 库与 Group、当前样式及默认临时引文语法是否适用，确认窗口及弹窗状态后，手工选择一次 **Update Citations and Bibliography**。确认 Word 已完成并保存副本后，运行第二条命令。出现弹窗或无法确认完成时停在当前状态。输出用途由验证报告确定，准备与验证命令均不更名或覆盖文件。以新路径保存每个报告。

`verify --pending` 仅审计临时引文和非引用内容。退出码 0 表示本次命令对应的检查通过，1 表示独立核验发现未通过项，2 表示输入、身份或交接条件不满足。报告中 `integrity_pass` 表示已计划位置与结构审核结果，`pass` 表示计划覆盖、保护条件和动态引用同时通过。核对 `unresolved`、`update_blockers`、`unsupported_stories`、`changed_package_parts` 及统计。

见[验证记录和已知限制](references/troubleshooting.md)。
