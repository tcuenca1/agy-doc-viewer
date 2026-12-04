import * as pdfjsLib from 'pdfjs-dist';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import type { DocumentMeta } from '../../shared/types.js';
import type { ActiveViewerHandle } from './viewer-types.js';

// Register bundled worker on globalThis so pdfjs-dist runs in-process without
// spawning an external Web Worker (respecting Antigravity's strict default-src 'none' CSP).
(globalThis as Record<string, unknown>).pdfjsWorker = pdfjsWorker;

const MIN_ZOOM = 0.4;
const MAX_ZOOM = 3.5;

export interface PdfViewerExtraOptions {
  label?: string;
  unitLabel?: string;
  notesByPage?: Record<string, string>;
}

export async function mountPdfViewer(
  stage: HTMLElement,
  controls: HTMLElement,
  doc: DocumentMeta,
  bytes: Uint8Array,
  onSelectionChange: () => void,
  extra: PdfViewerExtraOptions = {},
): Promise<ActiveViewerHandle> {
  stage.innerHTML = '';
  controls.innerHTML = '';

  const refLabel = extra.label ?? 'PDF';
  const unitLabel = extra.unitLabel ?? 'Página';
  const notesByPage = extra.notesByPage ?? {};
  const hasAnyNotes = Object.keys(notesByPage).length > 0;
  let showNotes = hasAnyNotes;

  const loadingTask = pdfjsLib.getDocument({
    data: bytes,
    useSystemFonts: true,
  });
  const pdfDoc: PDFDocumentProxy = await loadingTask.promise;

  const totalPages = pdfDoc.numPages;
  let currentPage = Math.min(Math.max(1, doc.initialPage ?? 1), totalPages);
  let zoom = 1.15;
  let renderVersion = 0;

  // Controls: page nav + zoom
  const navGroup = document.createElement('div');
  navGroup.className = 'control-group';

  const btnPrev = document.createElement('button');
  btnPrev.type = 'button';
  btnPrev.textContent = '‹';
  btnPrev.title = 'Anterior';

  const pageInput = document.createElement('input');
  pageInput.type = 'number';
  pageInput.min = '1';
  pageInput.max = String(totalPages);
  pageInput.value = String(currentPage);
  pageInput.className = 'page-input';
  pageInput.setAttribute('aria-label', 'Página actual');

  const pageTotalLabel = document.createElement('span');
  pageTotalLabel.className = 'control-label';
  pageTotalLabel.textContent = `/ ${totalPages}`;

  const btnNext = document.createElement('button');
  btnNext.type = 'button';
  btnNext.textContent = '›';
  btnNext.title = 'Siguiente';

  navGroup.append(btnPrev, pageInput, pageTotalLabel, btnNext);

  const zoomGroup = document.createElement('div');
  zoomGroup.className = 'control-group';

  const btnZoomOut = document.createElement('button');
  btnZoomOut.type = 'button';
  btnZoomOut.textContent = '−';
  btnZoomOut.title = 'Alejar';

  const zoomLabel = document.createElement('span');
  zoomLabel.className = 'control-label';
  zoomLabel.textContent = `${Math.round(zoom * 100)}%`;

  const btnZoomIn = document.createElement('button');
  btnZoomIn.type = 'button';
  btnZoomIn.textContent = '+';
  btnZoomIn.title = 'Acercar';

  const btnFitWidth = document.createElement('button');
  btnFitWidth.type = 'button';
  btnFitWidth.textContent = 'Ajustar';
  btnFitWidth.title = 'Ajustar al ancho';

  zoomGroup.append(btnZoomOut, zoomLabel, btnZoomIn, btnFitWidth);

  if (hasAnyNotes) {
    const btnNotes = document.createElement('button');
    btnNotes.type = 'button';
    btnNotes.textContent = 'Notas';
    btnNotes.title = 'Mostrar u ocultar notas del orador';
    btnNotes.addEventListener('click', () => {
      showNotes = !showNotes;
      updateNotesPanel();
    });
    zoomGroup.appendChild(btnNotes);
  }

  controls.append(navGroup, zoomGroup);

  // Viewport + canvas + selectable text layer (+ optional speaker notes bar)
  const shellWrapper = document.createElement('div');
  shellWrapper.className = 'pptx-wrapper';

  const viewportEl = document.createElement('div');
  viewportEl.className = 'pdf-viewport';

  const pageShell = document.createElement('div');
  pageShell.className = 'pdf-page-shell';

  const canvas = document.createElement('canvas');
  const textLayerEl = document.createElement('div');
  textLayerEl.className = 'pdf-text-layer';

  pageShell.append(canvas, textLayerEl);
  viewportEl.appendChild(pageShell);

  const notesBar = document.createElement('aside');
  notesBar.className = 'speaker-notes-bar';
  notesBar.hidden = true;

  shellWrapper.append(viewportEl, notesBar);
  stage.appendChild(shellWrapper);

  const updateNotesPanel = () => {
    const noteText = notesByPage[String(currentPage)];
    if (showNotes && noteText) {
      notesBar.hidden = false;
      notesBar.innerHTML = '';
      const heading = document.createElement('div');
      heading.className = 'speaker-notes-title';
      heading.textContent = `Notas del orador — ${unitLabel} ${currentPage}`;
      const body = document.createElement('p');
      body.className = 'speaker-notes-text';
      body.textContent = noteText;
      notesBar.append(heading, body);
    } else {
      notesBar.hidden = true;
    }
  };

  const renderPage = async (pageNum: number) => {
    const version = ++renderVersion;
    currentPage = Math.min(Math.max(1, pageNum), totalPages);
    pageInput.value = String(currentPage);
    btnPrev.disabled = currentPage <= 1;
    btnNext.disabled = currentPage >= totalPages;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;

    const page = await pdfDoc.getPage(currentPage);
    if (version !== renderVersion) return;

    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const cssViewport = page.getViewport({ scale: zoom });
    const renderViewport = page.getViewport({ scale: zoom * dpr });

    canvas.width = Math.floor(renderViewport.width);
    canvas.height = Math.floor(renderViewport.height);
    canvas.style.width = `${cssViewport.width}px`;
    canvas.style.height = `${cssViewport.height}px`;
    pageShell.style.width = `${cssViewport.width}px`;
    pageShell.style.height = `${cssViewport.height}px`;

    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    await page.render({
      canvas,
      canvasContext: ctx,
      viewport: renderViewport,
    }).promise;

    if (version !== renderVersion) return;

    // Render lightweight selectable text layer
    textLayerEl.innerHTML = '';
    const textContent = await page.getTextContent();
    if (version !== renderVersion) return;

    const frag = document.createDocumentFragment();
    for (const item of textContent.items) {
      if (!('str' in item) || !item.str) continue;
      const tx = pdfjsLib.Util.transform(cssViewport.transform, item.transform);
      const fontHeight = Math.hypot(tx[2], tx[3]);
      if (fontHeight < 1) continue;

      const span = document.createElement('span');
      span.textContent = item.str;
      span.style.left = `${tx[4]}px`;
      span.style.top = `${tx[5] - fontHeight}px`;
      span.style.fontSize = `${fontHeight}px`;
      span.style.fontFamily = 'sans-serif';
      frag.appendChild(span);
    }
    textLayerEl.appendChild(frag);
    updateNotesPanel();
    onSelectionChange();
  };

  const fitToWidth = async () => {
    const page = await pdfDoc.getPage(currentPage);
    const unscaled = page.getViewport({ scale: 1 });
    const availableWidth = Math.max(240, viewportEl.clientWidth - 40);
    zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, availableWidth / unscaled.width));
    await renderPage(currentPage);
  };

  btnPrev.addEventListener('click', () => void renderPage(currentPage - 1));
  btnNext.addEventListener('click', () => void renderPage(currentPage + 1));
  btnZoomOut.addEventListener('click', () => {
    zoom = Math.max(MIN_ZOOM, zoom / 1.2);
    void renderPage(currentPage);
  });
  btnZoomIn.addEventListener('click', () => {
    zoom = Math.min(MAX_ZOOM, zoom * 1.2);
    void renderPage(currentPage);
  });
  btnFitWidth.addEventListener('click', () => void fitToWidth());

  pageInput.addEventListener('change', () => {
    const parsed = Number.parseInt(pageInput.value, 10);
    if (Number.isFinite(parsed)) {
      void renderPage(parsed);
    } else {
      pageInput.value = String(currentPage);
    }
  });

  const onKeyDown = (event: KeyboardEvent) => {
    if (document.activeElement === pageInput) return;
    if (event.key === 'ArrowRight' || event.key === 'PageDown') {
      if (currentPage < totalPages) void renderPage(currentPage + 1);
    } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
      if (currentPage > 1) void renderPage(currentPage - 1);
    }
  };
  window.addEventListener('keydown', onKeyDown);

  // Initial fit-to-width render
  await fitToWidth();

  return {
    getReferenceContext(): string {
      return `Referencia ${refLabel}: "${doc.fileName}" — ${unitLabel} ${currentPage} de ${totalPages}\nRuta: ${doc.path}`;
    },
    getSelectedText(): string {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed) return '';
      if (
        !textLayerEl.contains(sel.anchorNode) &&
        !textLayerEl.contains(sel.focusNode) &&
        !notesBar.contains(sel.anchorNode) &&
        !notesBar.contains(sel.focusNode)
      ) {
        return '';
      }
      return sel.toString().trim();
    },
    destroy(): void {
      renderVersion += 1;
      window.removeEventListener('keydown', onKeyDown);
      void pdfDoc.destroy();
    },
  };
}
