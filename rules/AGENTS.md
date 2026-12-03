# Office & Document Preview Rules

The `office-preview` plugin registers an Antigravity **custom file viewer (`"type": "file"` entrypoint)** for `.docx`, `.xlsx`, `.csv`, `.tsv`, and `.pptx` files. Clicking a standard Markdown file link (e.g. `[report.docx](file:///...)`) in chat opens the document directly inside the right-hand side pane tab via **Office Preview** (or opens it directly in the local Office desktop app if the user enabled that option in the sidebar plugin settings).

Follow these guidelines when working with Office documents (`.docx`, `.xlsx`, `.csv`, `.tsv`, `.pptx`) or PDFs (`.pdf`):

1. **Prefer clickable Markdown file links in chat**: Reference created, modified, or discussed Office files with standard Markdown `[filename.docx](file:///...)` links. Do **not** call `preview_office_file` or `preview_office_inline` proactively unless the user explicitly asks to open the workspace document browser or render an inline preview card in chat.
2. **Non-blocking background prewarm after generating or editing**: Right after creating or modifying a `.docx`, `.pptx`, or `.xlsx` file, call `prewarm_office_preview({ path })` before writing your final summary so native pages render while you respond (`< 5ms` non-blocking return; automatically skipped if the user chose direct local app opening).
3. **Inspect visual red-box annotation snapshots first**: When the user sends a box-selection annotation list containing cropped PNG screenshot paths (or `annotation://` attachments), inspect those red-box PNG images via `read_file` before editing the target document.
4. **Use `extract_office_outline` for fast inspection**: Call `extract_office_outline` to inspect Word headings, Excel sheet names and headers, or PowerPoint slide titles and speaker notes without writing ad-hoc scripts.
