# Agy Doc Viewer Routing Rule

When the user asks to open, view, show, or preview a local document or image file with extension `.pdf`, `.docx`, `.pptx`, `.jpg`, `.jpeg`, `.png`, `.webp`, or `.svg` (including files uploaded/attached to the prompt), immediately invoke the `open_document` tool from the `agy-doc-viewer` MCP server instead of only printing a `file://` link.

- Use `open_document` by default so the document opens in the side pane (`Doc Viewer`).
- Use `preview_document_inline` only when the user explicitly asks to preview the file inline inside the chat.
- When opening a file uploaded into the chat (whose path is under `.user_uploaded/media_*`), pass the original filename in the optional `title` parameter whenever it is known so the viewer and recent list show a human-readable name.
- After calling `open_document`, confirm the document name and that it is open in the **Doc Viewer** side pane, and avoid adding a competing clickable `file://` link to binary documents (`.docx`, `.pptx`, `.pdf`) so the user stays in the formatted Doc Viewer rather than opening Antigravity's raw file view.
