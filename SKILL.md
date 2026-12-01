---
name: endnote-word-citations
description: Prepare and verify EndNote Cite While You Write citations in Word DOCX files. Use for author–year text replacement in body paragraphs, plain tables and captions, or explicit table mapping. Uses an operator-confirmed EndNote Group snapshot and an isolated Word copy for CWYW.
---

# EndNote citations in Word

Use author–year replacement for existing author–year text. Use table mapping for explicit item-to-reference mappings into empty cells.

- Keep the source Word file read-only. Write only to a new `*_pending.docx` path. Existing files, including reports, are opened with exclusive-create semantics.
- Confirm the target library, Group and its full visible record count in EndNote. Prefer a local EndNote native XML export of the entire current Group when it provides matching database IDs and record numbers. This avoids inserting the entire Group into a scratch Word document. Use a scratch document with genuine CWYW fields when export identity cannot be verified. Use supplied RIS files for DOI, title and version evidence during matching.
- Keep the EndNote library, Group membership, application settings and output style intact. Generate the final dynamic fields through Word's CWYW and verify their database ID and records after saving.
- Review unresolved and unsupported entries in the plan. Replace a citation group only when all its references match. Keep ambiguous positions and protected content verbatim.
- Prepare temporary citations offline. Verify noncitation content and the exact replacement ranges before any CWYW handoff.
- Run the handoff check before an operator opens the isolated copy and runs CWYW. A handoff report is preparation evidence. After CWYW, independently verify the saved Word copy and report both whole-document status and counts of verified positions and occurrences.

Read [the command guide](codex-integration.md) for inputs and stage commands, [field details](references/field-format.md) for temporary syntax and audit criteria, and [failure handling and validation status](references/troubleshooting.md) for stop conditions and tested capabilities.
