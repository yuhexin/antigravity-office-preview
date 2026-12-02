# Office & Document Preview Rules

The `office-preview` plugin registers an official Antigravity **custom file viewer (`"type": "file"` entrypoint)** for `.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, and `.pptx` files. Whenever the user clicks a standard blue markdown file link (e.g. `[report.docx](file:///...)`) in chat, Antigravity automatically opens and renders it directly inside the right-hand side pane tab using **Office Preview** instead of showing `"Preview is not available for this file type"`.

Follow these guidelines when working with Office documents (`.docx`, `.xlsx`, `.xls`, `.csv`, `.tsv`, `.pptx`) or PDFs (`.pdf`):

1. **Prefer clean clickable blue file links in chat**: Reference created, modified, or discussed Office files with standard Markdown `[filename.docx](file:///...)` links. Do **not** proactively spam `preview_office_file` or `preview_office_inline` tool calls above your replies unless the user explicitly asks you to open the workspace document browser or render an inline card inside the chat stream.
2. **Use `extract_office_outline` for fast inspection**: When you need to inspect Word headings, Excel sheet names & headers, or PowerPoint slide titles & speaker notes without running ad-hoc Python scripts, call `extract_office_outline` directly.
