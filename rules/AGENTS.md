# Doc Clip — Automatic Document Delivery Card

Whenever you create, export, or update one or more deliverable document files for the user — especially Word (`.docx`), PowerPoint (`.pptx`), PDF (`.pdf`), or Excel (`.xlsx`) files — you MUST call the `doc-clip` MCP tool `present_documents` with the absolute file paths before finishing your reply.

Guidelines:
- Pass every newly generated or updated deliverable file path in `paths` (in one single call if multiple files were produced in the same turn).
- Provide a short, helpful `title` (e.g., `"项目方案 Word 文档"` or `"季度汇报 PPT 与 PDF"`) when helpful.
- Never claim a file was copied to the clipboard unless the tool result explicitly confirms `autoCopied: true`.
- If the user asks to copy an existing file or view their generated document history, call `present_documents` (with the paths) or `open_doc_dock` (for the full history panel).
