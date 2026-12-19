---
name: word-viewer
description: Open, preview, navigate, live-reload, and export Microsoft Word (.docx) documents directly inside Antigravity's Word Viewer pane — including exporting Markdown/chat content (with LaTeX equations & academic three-line tables) to native .docx, exporting .docx to PDF/HTML/Markdown, and exporting comments/revisions/outline review reports.
---

# Word Viewer

Word Viewer works in two complementary ways inside Antigravity:

## 1. Clickable Chat Pill (`sidecar://`) — Click to open in Right Side Pane

Whenever you reference, create, export, or update a `.docx` file in chat, emit a clickable `sidecar://` pill so the user can click it directly to open and render that Word file in the right side pane:

```markdown
[filename.docx](sidecar://word-viewer/viewer/?file=<percent-encoded-absolute-path>)
```

- Replace `\` with `/` before URL-encoding (e.g. `F:/Project/report.docx` → `F%3A%2FProject%2Freport.docx`).
- Optional query params: `&heading=<encoded-heading>`, `&q=<encoded-search>`, `&mode=page|reflow`.

## 2. MCP App Tools (Viewing, Generating, and Exporting)

- **`open_word_document`** — Opens or refreshes a `.docx` in the interactive **Word Viewer** side pane (`aux_pane`) with text-selection AI actions (**添加到对话框 / 解读 / 润色**). Pass `refresh: true` after editing a document.
- **`export_markdown_to_docx`** — Converts Markdown (headings, GFM tables, lists, blockquotes, code blocks, and LaTeX `$...$` / `$$...$$` formulas) into a native `.docx` file with **editable Word OMML equations** and **academic three-line tables** (`preset: "academic" | "business" | "minimal"`), and immediately previews it in Word Viewer.
- **`export_word_review_report`** — Exports a `.docx`'s metadata, outline, comments, and tracked changes into a standalone review report (`.docx` or `.md`).
- **`export_word_as`** — Exports an existing `.docx` to Markdown (`.md` with LaTeX math), PDF (`.pdf` via LibreOffice or Windows Word/WPS COM), or a timestamped `.docx` copy.
- **`inspect_word_structure`** — Text-only inspection of outline, stats, comments, and tracked changes without touching the UI.

## Live Preview with Word Editing

After editing or generating a `.docx` file:
1. Ensure the `.docx` file is saved to disk.
2. Call `open_word_document(filePath=..., refresh=true)` (or `export_markdown_to_docx`) AND include the clickable `[filename.docx](sidecar://word-viewer/viewer/?file=...)` pill in your response.
