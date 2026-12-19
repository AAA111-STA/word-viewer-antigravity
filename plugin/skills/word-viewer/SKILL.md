---
name: word-viewer
description: Open, preview, navigate, and live-reload Microsoft Word (.docx) documents directly inside Antigravity's Word Viewer pane. Use whenever the user asks to view, preview, open, or visually inspect a .docx file, or immediately after editing a Word document when live visual feedback is helpful.
---

# Word Viewer

Word Viewer works in two complementary ways inside Antigravity:

## 1. Clickable Chat Pill (`sidecar://`) — Click to open in Right Side Pane

Whenever you reference, create, or update a `.docx` file in chat, emit a clickable `sidecar://` pill so the user can click it directly to open and render that Word file in the right side pane:

```markdown
[filename.docx](sidecar://word-viewer/viewer/?file=<percent-encoded-absolute-path>)
```

- Replace `\` with `/` before URL-encoding (e.g. `F:/Project/report.docx` → `F%3A%2FProject%2Freport.docx`).
- Optional query params: `&heading=<encoded-heading>`, `&q=<encoded-search>`, `&mode=page|reflow`.

## 2. Proactive MCP App Tools (`open_word_document` / `inspect_word_structure`)

- **`open_word_document`** — Programmatically opens or updates the Word Viewer side pane (`aux_pane`) with full AI bidirectional integration (text selection → attach context / ask AI):
  - Pass `filePath`, optional `heading`, `searchQuery`, `viewMode`, and `refresh: true` after editing a `.docx`.
  - Call with `{}` to open the home screen (file browser + drag-and-drop).
- **`inspect_word_structure`** — Text-only inspection of outline, stats, comments, and tracked changes without touching the UI.

## Live Preview with Word Editing

After editing a `.docx` file (via `word-mcp-live`, `microsoft-wps-live`, `python-docx`, or scripts):
1. Ensure the `.docx` file is saved to disk.
2. Either call `open_word_document(filePath=..., refresh=true)` to immediately push the refresh to the side pane, AND/OR include the clickable `[filename.docx](sidecar://word-viewer/viewer/?file=...)` pill in your response. The viewer also polls file fingerprints automatically when Live Watch is on.
