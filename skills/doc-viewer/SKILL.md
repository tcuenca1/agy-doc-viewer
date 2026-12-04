---
name: doc-viewer
description: >-
  Open and preview local PDF, DOCX, PPTX, and image files (.pdf, .docx, .pptx,
  .jpg, .jpeg, .png, .webp, .svg) directly inside Antigravity's side pane or
  inline in the chat using the Agy Doc Viewer MCP App.
---

# Agy Doc Viewer

Use the `agy-doc-viewer` MCP server tools whenever the user wants to visually
inspect a local PDF, Word document (`.docx`), PowerPoint deck (`.pptx`), or
image inside Antigravity.

## Choosing the right tool

- **`open_document`** (default): Opens the file in the **side pane (`aux_pane`)**
  so the user can read, zoom, navigate pages/slides, and send highlighted
  excerpts or page/slide references back to the chat while keeping the
  conversation visible. Calling `open_document` again updates the open pane
  (for example, jumping to a specific `page` in a PDF or slide in a PPTX).
- **`preview_document_inline`**: Use when the user explicitly asks to preview a
  document or image *inline* inside the conversation message stream.

## Tips

- Always pass an absolute local path (or `~/...` path).
- When opening an uploaded chat attachment (`media_*`), pass the original document filename in the optional `title` parameter if known.
- For PDFs and PPTX decks, pass the optional `page` parameter (1-based) when
  referring to a specific page or slide.
- Call `open_document` with `{}` if the user simply wants to open the Doc Viewer
  launcher to pick from recent files.
- Avoid printing a competing `file://` link to `.docx`/`.pptx`/`.pdf` after
  calling `open_document`, since clicking a `file://` link opens Antigravity's
  raw file view instead of the formatted Doc Viewer pane.
