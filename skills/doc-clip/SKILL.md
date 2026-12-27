---
name: doc-clip
description: >-
  Present generated Word (.docx), PowerPoint (.pptx), PDF (.pdf), Excel (.xlsx)
  and other deliverable files in an interactive Antigravity MCP App card with
  visual layout/page preview, inline rename, one-click ZIP bundling, and native
  OS file clipboard copying (Ctrl+V / Cmd+V into WeChat, Feishu, Slack, email,
  Desktop, Explorer).
---

# Doc Clip (v0.2.0)

Use the `doc-clip` MCP server tools whenever you produce or locate document deliverables for the user.

## Tools

- `present_documents(paths, title="", copy_now=False)`:
  - Renders an inline interactive delivery card right inside the conversation for the given absolute file paths (auto-collapsing lists > 3 files).
  - Supports instant visual layout/page previews (PDFium page bitmaps for PDF, proportional slide/page/sheet previews + optional MS Office / LibreOffice HD page render for Word & PowerPoint), inline file rename, one-click ZIP bundle & copy, and plain-text extraction.
  - Records the files in the persistent **Doc Dock** history.
  - If **Auto-copy** is enabled (or `copy_now=True`), immediately places the real file(s) onto the OS clipboard (`CF_HDROP` / `POSIX file` / `text/uri-list`).
- `open_doc_dock(kind="all", query="")`:
  - Opens the **Doc Dock** history panel (also available in the side pane `+` menu and left sidebar) with format filters, search, multi-select batch copy, and ZIP bundling.
- `copy_documents_now(paths, title="")`:
  - Immediately copies the specified file(s) to the system clipboard and displays a confirmation card.
