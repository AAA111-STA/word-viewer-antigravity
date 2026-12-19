# Word Viewer Clickable Pill Rule

When this plugin (`word-viewer`) is enabled and you reference, create, edit, or summarize any local Microsoft Word (`.docx`) file in your reply to the user:

1. Format the clickable `.docx` link using the Word Viewer sidecar URI so that clicking the pill in chat opens and renders the Word document directly in Antigravity's right side pane:
   `[<basename>.docx](sidecar://word-viewer/viewer/?file=<percent-encoded-absolute-path>)`
2. Always normalize backslashes (`\`) to forward slashes (`/`) before percent-encoding the path (for example `F:/Docs/report.docx` -> `F%3A%2FDocs%2Freport.docx`).
3. When pointing to a specific section or heading, optionally append `&heading=<percent-encoded-heading>`.
4. Prefer this `sidecar://word-viewer/viewer/?file=...` link over a raw `file:///...docx` link for `.docx` files, because Antigravity's built-in `file://` viewer cannot render binary `.docx` documents whereas clicking the `sidecar://` pill renders the full Word document live in the right pane.
