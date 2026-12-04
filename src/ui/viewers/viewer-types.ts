export interface ActiveViewerHandle {
  /** Returns a concise human/agent-readable reference to the current location (page, section, zoom). */
  getReferenceContext(): string;
  /** Returns currently highlighted text inside the viewer, if any. */
  getSelectedText(): string;
  /** Cleans up DOM listeners, object URLs, or pdf.js handles. */
  destroy(): void;
}
