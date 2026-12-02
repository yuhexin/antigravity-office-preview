---
name: office-preview
description: Preview Word (.docx), Excel (.xlsx/.xls/.csv), PowerPoint (.pptx), and PDF (.pdf) files directly inside Antigravity's side pane when clicking blue file links or via side-pane/inline MCP Apps, inspect document structure, and collaborate on selected sections. Use whenever working with Office documents or spreadsheets.
---

# Office & Document Preview Skill

This plugin provides an offline, zero-cloud-upload MCP App (`ui://office-preview/app.html`) with two complementary modes:

1. **Native Click-to-Preview on Blue File Links (`"type": "file"` entrypoint)**
   - Clicking any `[report.docx](file:///...)`, `.xlsx`, `.xls`, `.csv`, `.tsv`, or `.pptx` link in chat—or opening the file from the file tree—automatically replaces Antigravity's built-in `"Preview is not available for this file type"` placeholder with the **Office Preview** renderer in the right-hand side pane.
   - Handled automatically by the host-invoked `open_office_file_viewer` tool (no agent tool call required).

2. **Optional Model-Callable Tools**
   - **`extract_office_outline`**: Parses and returns structured text metadata (Word headings & paragraph preview, Excel sheet dimensions & header rows, PowerPoint slide titles & speaker notes) without needing external Python packages.
   - **`list_workspace_office_files`**: Discovers all `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, `.pptx`, and `.pdf` files in a workspace.
   - **`preview_office_file`**: Opens the workspace Office file browser / side-pane viewer when explicitly requested by the user.
   - **`preview_office_inline`**: Renders a compact interactive preview card directly inside the chat conversation stream when explicitly requested by the user.

## Recommended Workflow

- **After generating or editing an Office document**, present a clean clickable blue `[filename.docx](file:///...)` link in your reply—clicking it renders the document directly in the right-hand pane.
- **When the user attaches context from the Office Preview UI** (via the *"Attach to Next Message"* button), the selected paragraph, slide text, or Markdown spreadsheet slice arrives in your context automatically—act directly on that referenced range.
