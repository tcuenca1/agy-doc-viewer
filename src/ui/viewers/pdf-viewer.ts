import * as pdfjsLib from 'pdfjs-dist';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';
import type { PDFDocumentProxy } from 'pdfjs-dist';
import type { DocumentMeta } from '../../shared/types.js';
import { t } from '../i18n.js';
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

interface PageSlot {
  pageNum: number;
  shell: HTMLDivElement;
  canvas: HTMLCanvasElement;
  textLayer: HTMLDivElement;
  baseWidth: number;
  baseHeight: number;
  renderedZoom: number | null;
  rendering: boolean;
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

  const s = t();
  const refLabel = extra.label ?? 'PDF';
  const unitLabel = extra.unitLabel ?? s.page;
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
  let destroyed = false;
  let renderEpoch = 0;
  let wheelZoomTimer: number | undefined;

  // --- Controls ---
  const navGroup = document.createElement('div');
  navGroup.className = 'control-group';

  const btnPrev = document.createElement('button');
  btnPrev.type = 'button';
  btnPrev.textContent = '‹';
  btnPrev.title = s.prev;

  const pageInput = document.createElement('input');
  pageInput.type = 'number';
  pageInput.min = '1';
  pageInput.max = String(totalPages);
  pageInput.value = String(currentPage);
  pageInput.className = 'page-input';
  pageInput.setAttribute('aria-label', unitLabel);

  const pageTotalLabel = document.createElement('span');
  pageTotalLabel.className = 'control-label';
  pageTotalLabel.textContent = `/ ${totalPages}`;

  const btnNext = document.createElement('button');
  btnNext.type = 'button';
  btnNext.textContent = '›';
  btnNext.title = s.next;

  navGroup.append(btnPrev, pageInput, pageTotalLabel, btnNext);

  const zoomGroup = document.createElement('div');
  zoomGroup.className = 'control-group';

  const btnZoomOut = document.createElement('button');
  btnZoomOut.type = 'button';
  btnZoomOut.textContent = '−';
  btnZoomOut.title = s.zoomOut;

  const zoomLabel = document.createElement('span');
  zoomLabel.className = 'control-label';
  zoomLabel.textContent = `${Math.round(zoom * 100)}%`;

  const btnZoomIn = document.createElement('button');
  btnZoomIn.type = 'button';
  btnZoomIn.textContent = '+';
  btnZoomIn.title = s.zoomIn;

  const btnFitWidth = document.createElement('button');
  btnFitWidth.type = 'button';
  btnFitWidth.textContent = s.fit;
  btnFitWidth.title = s.fitWidth;

  zoomGroup.append(btnZoomOut, zoomLabel, btnZoomIn, btnFitWidth);

  const notesBar = document.createElement('aside');
  notesBar.className = 'speaker-notes-bar';
  notesBar.hidden = true;

  const updateNotesPanel = () => {
    const noteText = notesByPage[String(currentPage)];
    if (showNotes && noteText) {
      notesBar.hidden = false;
      notesBar.innerHTML = '';
      const heading = document.createElement('div');
      heading.className = 'speaker-notes-title';
      heading.textContent = t().speakerNotesHeading(unitLabel, currentPage);
      const body = document.createElement('p');
      body.className = 'speaker-notes-text';
      body.textContent = noteText;
      notesBar.append(heading, body);
    } else {
      notesBar.hidden = true;
    }
  };

  if (hasAnyNotes) {
    const btnNotes = document.createElement('button');
    btnNotes.type = 'button';
    btnNotes.textContent = s.notes;
    btnNotes.title = s.notesTitle;
    btnNotes.addEventListener('click', () => {
      showNotes = !showNotes;
      updateNotesPanel();
    });
    zoomGroup.appendChild(btnNotes);
  }

  controls.append(navGroup, zoomGroup);

  // --- Continuous scrollable viewport ---
  const shellWrapper = document.createElement('div');
  shellWrapper.className = 'pptx-wrapper';

  const viewportEl = document.createElement('div');
  viewportEl.className = 'pdf-viewport';

  shellWrapper.append(viewportEl, notesBar);
  stage.appendChild(shellWrapper);

  // Measure first page to size initial page shells
  const firstPage = await pdfDoc.getPage(1);
  const firstUnscaled = firstPage.getViewport({ scale: 1 });
  const initialAvailW = Math.max(240, viewportEl.clientWidth - 40);
  zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, initialAvailW / firstUnscaled.width));
  zoomLabel.textContent = `${Math.round(zoom * 100)}%`;

  const slots: PageSlot[] = [];
  for (let pageNum = 1; pageNum <= totalPages; pageNum += 1) {
    const shell = document.createElement('div');
    shell.className = 'pdf-page-shell';
    shell.dataset.page = String(pageNum);
    shell.style.width = `${Math.round(firstUnscaled.width * zoom)}px`;
    shell.style.height = `${Math.round(firstUnscaled.height * zoom)}px`;

    const canvas = document.createElement('canvas');
    const textLayer = document.createElement('div');
    textLayer.className = 'pdf-text-layer';

    shell.append(canvas, textLayer);
    viewportEl.appendChild(shell);

    slots.push({
      pageNum,
      shell,
      canvas,
      textLayer,
      baseWidth: firstUnscaled.width,
      baseHeight: firstUnscaled.height,
      renderedZoom: null,
      rendering: false,
    });
  }

  const syncNavState = () => {
    pageInput.value = String(currentPage);
    btnPrev.disabled = currentPage <= 1;
    btnNext.disabled = currentPage >= totalPages;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    updateNotesPanel();
  };

  const renderSlot = async (slot: PageSlot, epoch: number): Promise<void> => {
    if (destroyed || epoch !== renderEpoch) return;
    if (slot.rendering || slot.renderedZoom === zoom) return;

    slot.rendering = true;
    try {
      const page = await pdfDoc.getPage(slot.pageNum);
      if (destroyed || epoch !== renderEpoch) return;

      const unscaled = page.getViewport({ scale: 1 });
      slot.baseWidth = unscaled.width;
      slot.baseHeight = unscaled.height;

      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const cssViewport = page.getViewport({ scale: zoom });
      const renderViewport = page.getViewport({ scale: zoom * dpr });

      slot.canvas.width = Math.floor(renderViewport.width);
      slot.canvas.height = Math.floor(renderViewport.height);
      slot.canvas.style.width = `${cssViewport.width}px`;
      slot.canvas.style.height = `${cssViewport.height}px`;
      slot.shell.style.width = `${cssViewport.width}px`;
      slot.shell.style.height = `${cssViewport.height}px`;

      const ctx = slot.canvas.getContext('2d');
      if (!ctx) return;

      await page.render({
        canvas: slot.canvas,
        canvasContext: ctx,
        viewport: renderViewport,
      }).promise;

      if (destroyed || epoch !== renderEpoch) return;

      slot.textLayer.innerHTML = '';
      const textContent = await page.getTextContent();
      if (destroyed || epoch !== renderEpoch) return;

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
      slot.textLayer.appendChild(frag);
      slot.renderedZoom = zoom;
      onSelectionChange();
    } finally {
      slot.rendering = false;
    }
  };

  const renderVisibleSlots = () => {
    const epoch = renderEpoch;
    const viewRect = viewportEl.getBoundingClientRect();
    const margin = 500;
    for (const slot of slots) {
      const r = slot.shell.getBoundingClientRect();
      if (r.bottom >= viewRect.top - margin && r.top <= viewRect.bottom + margin) {
        void renderSlot(slot, epoch);
      }
    }
  };

  const observer = new IntersectionObserver(
    (entries) => {
      const epoch = renderEpoch;
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const pageNum = Number((entry.target as HTMLElement).dataset.page);
        const slot = slots[pageNum - 1];
        if (slot) {
          void renderSlot(slot, epoch);
        }
      }
    },
    {
      root: viewportEl,
      rootMargin: '500px 0px',
    },
  );

  for (const slot of slots) {
    observer.observe(slot.shell);
  }

  const updateCurrentPageFromScroll = () => {
    const viewTop = viewportEl.getBoundingClientRect().top;
    let activePage = 1;
    for (const slot of slots) {
      if (slot.shell.getBoundingClientRect().top - viewTop <= 140) {
        activePage = slot.pageNum;
      } else {
        break;
      }
    }
    if (activePage !== currentPage) {
      currentPage = activePage;
      syncNavState();
    }
  };

  const scrollToPage = (pageNum: number, behavior: ScrollBehavior = 'smooth') => {
    const clamped = Math.min(Math.max(1, pageNum), totalPages);
    currentPage = clamped;
    syncNavState();
    const slot = slots[clamped - 1];
    if (slot) {
      slot.shell.scrollIntoView({ behavior, block: 'start' });
      void renderSlot(slot, renderEpoch);
    }
  };

  const applyZoom = (nextZoom: number) => {
    const clamped = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, nextZoom));
    if (Math.abs(clamped - zoom) < 0.005) return;

    const anchorPage = currentPage;
    zoom = clamped;
    renderEpoch += 1;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;

    for (const slot of slots) {
      slot.renderedZoom = null;
      slot.shell.style.width = `${Math.round(slot.baseWidth * zoom)}px`;
      slot.shell.style.height = `${Math.round(slot.baseHeight * zoom)}px`;
    }

    slots[anchorPage - 1]?.shell.scrollIntoView({ behavior: 'auto', block: 'start' });
    renderVisibleSlots();
  };

  const fitToWidth = () => {
    const slot = slots[currentPage - 1] ?? slots[0];
    const availW = Math.max(240, viewportEl.clientWidth - 40);
    applyZoom(availW / slot.baseWidth);
  };

  // Controls & events
  btnPrev.addEventListener('click', () => scrollToPage(currentPage - 1));
  btnNext.addEventListener('click', () => scrollToPage(currentPage + 1));
  btnZoomOut.addEventListener('click', () => applyZoom(zoom / 1.15));
  btnZoomIn.addEventListener('click', () => applyZoom(zoom * 1.15));
  btnFitWidth.addEventListener('click', () => fitToWidth());

  pageInput.addEventListener('change', () => {
    const parsed = Number.parseInt(pageInput.value, 10);
    if (Number.isFinite(parsed)) {
      scrollToPage(parsed);
    } else {
      pageInput.value = String(currentPage);
    }
  });

  const onScroll = () => updateCurrentPageFromScroll();
  viewportEl.addEventListener('scroll', onScroll, { passive: true });

  // Ctrl + Scroll (or Cmd + Scroll on macOS) zooms the PDF smoothly
  let pendingZoom = zoom;
  const onWheel = (event: WheelEvent) => {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    const factor = event.deltaY < 0 ? 1.1 : 1 / 1.1;
    pendingZoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, (wheelZoomTimer ? pendingZoom : zoom) * factor));
    zoomLabel.textContent = `${Math.round(pendingZoom * 100)}%`;
    window.clearTimeout(wheelZoomTimer);
    wheelZoomTimer = window.setTimeout(() => {
      wheelZoomTimer = undefined;
      applyZoom(pendingZoom);
    }, 80);
  };
  viewportEl.addEventListener('wheel', onWheel, { passive: false });

  const onKeyDown = (event: KeyboardEvent) => {
    if (document.activeElement === pageInput) return;
    if (event.key === 'ArrowRight' || event.key === 'PageDown') {
      if (currentPage < totalPages) scrollToPage(currentPage + 1);
    } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
      if (currentPage > 1) scrollToPage(currentPage - 1);
    }
  };
  window.addEventListener('keydown', onKeyDown);

  syncNavState();
  if (currentPage > 1) {
    scrollToPage(currentPage, 'auto');
  }
  renderVisibleSlots();

  return {
    getReferenceContext(): string {
      return t().refPdf(refLabel, doc.fileName, unitLabel, currentPage, totalPages, doc.path);
    },
    getSelectedText(): string {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed) return '';
      if (
        !viewportEl.contains(sel.anchorNode) &&
        !viewportEl.contains(sel.focusNode) &&
        !notesBar.contains(sel.anchorNode) &&
        !notesBar.contains(sel.focusNode)
      ) {
        return '';
      }
      return sel.toString().trim();
    },
    destroy(): void {
      destroyed = true;
      renderEpoch += 1;
      window.clearTimeout(wheelZoomTimer);
      observer.disconnect();
      viewportEl.removeEventListener('scroll', onScroll);
      viewportEl.removeEventListener('wheel', onWheel);
      window.removeEventListener('keydown', onKeyDown);
      void pdfDoc.destroy();
    },
  };
}
