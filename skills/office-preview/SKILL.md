---
name: office-preview
description: Preview Word (.docx), Excel (.xlsx/.csv/.tsv), PowerPoint (.pptx), and PDF (.pdf) files directly inside Antigravity's side pane or chat stream, box-annotate pages with cropped PNG snapshots, prewarm previews, and share selected ranges back to chat. Use whenever working with Office documents or spreadsheets.
---

# Office & Document Preview Skill

This plugin provides an offline MCP App (`ui://office-preview/app.html`) with lightweight zero-residue session rendering:

1. **Click-to-Preview or Direct Local Open (`"type": "file"` entrypoint)**
   - Clicking `[report.docx](file:///...)` for `.docx`, `.xlsx`, `.csv`, `.tsv`, or `.pptx` in chat or the file tree opens **Office Preview** in the right-hand side pane (read-only copy without locking the source file), or launches the local Microsoft Office / default desktop app if the user toggled **Direct Local Open** on the plugin home screen.
   - Inside native layout previews, users can draw red annotation boxes (`✏️ 批注`), click the 1-click **`🗑️ 删除`** shortcut or enter revision instructions, and send structured checklists + cropped PNG snapshots straight back to chat.

2. **Model-Callable Tools**
   - **`prewarm_office_preview`**: Non-blocking (`< 5ms`) background warmer for a freshly generated or edited `.docx` / `.pptx` / `.xlsx` / `.pdf` file. Call right after finishing file edits while composing your reply.
   - **`extract_office_outline`**: Extracts Word headings and excerpts, Excel sheet names and header rows, or PowerPoint slide titles and speaker notes.
   - **`list_workspace_office_files`**: Lists `.docx`, `.xlsx`, `.csv`, `.tsv`, `.pptx`, and `.pdf` files in a workspace.
   - **`preview_office_file`**: Opens the workspace Office file browser / side-pane viewer when explicitly requested.
   - **`preview_office_inline`**: Renders a compact interactive preview card inline in chat when explicitly requested.

## Recommended Workflow

- **After generating or editing an Office document**: call `prewarm_office_preview({ path })` non-blockingly and include a clean `[filename.docx](file:///...)` link in your reply.
- **When the user sends visual box annotations or selection context**: view any referenced red-box PNG snapshots via `read_file` to pinpoint the exact paragraph, table, formula, or figure before updating the document.
