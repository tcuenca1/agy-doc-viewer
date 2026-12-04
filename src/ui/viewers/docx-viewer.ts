import { renderAsync } from 'docx-preview';
import type { DocumentMeta, DocxResponse } from '../../shared/types.js';
import { t } from '../i18n.js';
import type { ActiveViewerHandle } from './viewer-types.js';

const MIN_ZOOM = 0.45;
const MAX_ZOOM = 2.5;
const FALLBACK_PAGE_HEIGHT_PX = 1056; // US Letter (11in @ 96dpi)

export interface MountDocxViewerOptions {
  doc: DocumentMeta;
  bytes: Uint8Array;
  loadReaderFallback: () => Promise<DocxResponse>;
  onSelectionChange: () => void;
}

export async function mountDocxViewer(
  stage: HTMLElement,
  controls: HTMLElement,
  options: MountDocxViewerOptions,
): Promise<ActiveViewerHandle> {
  const { doc, bytes, loadReaderFallback, onSelectionChange } = options;
  stage.innerHTML = '';
  controls.innerHTML = '';

  const s = t();
  let mode: 'page' | 'reader' = 'page';
  let zoom = 1;
  let currentPage = 1;
  let totalPages = 1;
  let estimatedPageHeight = FALLBACK_PAGE_HEIGHT_PX;
  let usingEstimatedPagination = false;
  let readerFontSize = 14;
  let activeHeadingText = s.topOfDoc;
  let readerLoaded = false;
  let readerData: DocxResponse | null = null;
  let tocVisible = true;

  // --- Controls ---
  const modeGroup = document.createElement('div');
  modeGroup.className = 'control-group';

  const btnPageMode = document.createElement('button');
  btnPageMode.type = 'button';
  btnPageMode.textContent = s.modePage;
  btnPageMode.title = s.modePageTitle;

  const btnReaderMode = document.createElement('button');
  btnReaderMode.type = 'button';
  btnReaderMode.textContent = s.modeReader;
  btnReaderMode.title = s.modeReaderTitle;

  modeGroup.append(btnPageMode, btnReaderMode);

  // Page-mode zoom controls
  const zoomGroup = document.createElement('div');
  zoomGroup.className = 'control-group';

  const pageBadge = document.createElement('span');
  pageBadge.className = 'control-label';
  pageBadge.textContent = 'P. 1/1';

  const btnZoomOut = document.createElement('button');
  btnZoomOut.type = 'button';
  btnZoomOut.textContent = '−';
  btnZoomOut.title = s.zoomOut;

  const zoomLabel = document.createElement('span');
  zoomLabel.className = 'control-label';
  zoomLabel.textContent = '100%';

  const btnZoomIn = document.createElement('button');
  btnZoomIn.type = 'button';
  btnZoomIn.textContent = '+';
  btnZoomIn.title = s.zoomIn;

  const btnFitWidth = document.createElement('button');
  btnFitWidth.type = 'button';
  btnFitWidth.textContent = s.fit;
  btnFitWidth.title = s.fitWidth;

  zoomGroup.append(pageBadge, btnZoomOut, zoomLabel, btnZoomIn, btnFitWidth);

  // Reader-mode controls
  const readerGroup = document.createElement('div');
  readerGroup.className = 'control-group';
  readerGroup.hidden = true;

  const btnToc = document.createElement('button');
  btnToc.type = 'button';
  btnToc.textContent = s.outline;
  btnToc.title = s.outlineTitle;

  const btnFontDown = document.createElement('button');
  btnFontDown.type = 'button';
  btnFontDown.textContent = 'A−';
  btnFontDown.title = s.fontDown;

  const fontLabel = document.createElement('span');
  fontLabel.className = 'control-label';
  fontLabel.textContent = `${readerFontSize}px`;

  const btnFontUp = document.createElement('button');
  btnFontUp.type = 'button';
  btnFontUp.textContent = 'A+';
  btnFontUp.title = s.fontUp;

  readerGroup.append(btnToc, btnFontDown, fontLabel, btnFontUp);
  controls.append(modeGroup, zoomGroup, readerGroup);

  // --- Page-mode DOM (docx-preview) ---
  const pageScroll = document.createElement('div');
  pageScroll.className = 'docx-page-viewport';

  const styleHost = document.createElement('div');
  styleHost.style.display = 'none';

  const scaleCanvas = document.createElement('div');
  scaleCanvas.className = 'docx-page-scale-host';

  const pageBody = document.createElement('div');
  pageBody.className = 'docx-page-body';

  scaleCanvas.appendChild(pageBody);
  pageScroll.append(styleHost, scaleCanvas);

  // --- Reader-mode DOM (mammoth HTML fallback) ---
  const readerLayout = document.createElement('div');
  readerLayout.className = 'docx-layout';
  readerLayout.hidden = true;

  const toc = document.createElement('aside');
  toc.className = 'docx-toc';

  const readerScroll = document.createElement('div');
  readerScroll.className = 'docx-scroll';

  const article = document.createElement('article');
  article.className = 'docx-article';
  readerScroll.appendChild(article);
  readerLayout.append(toc, readerScroll);

  stage.append(pageScroll, readerLayout);

  // Render DOCX with Word page dimensions, margins, spacing, headers & footers
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: doc.mimeType });

  await renderAsync(blob, pageBody, styleHost, {
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    useBase64URL: true,
    className: 'docx-word',
  });

  const getPageSections = (): HTMLElement[] =>
    Array.from(pageBody.querySelectorAll<HTMLElement>('section.docx-word'));

  /**
   * When a DOCX was generated without explicit <w:lastRenderedPageBreak/> markers,
   * docx-preview outputs one tall section. Add subtle visual page-break guides
   * every standard page height so users can see page boundaries clearly.
   */
  const applyVisualPageDividers = () => {
    const sections = getPageSections();
    if (sections.length !== 1) {
      usingEstimatedPagination = false;
      return;
    }

    const section = sections[0];
    const computedMinH = Number.parseFloat(getComputedStyle(section).minHeight);
    estimatedPageHeight =
      Number.isFinite(computedMinH) && computedMinH >= 600
        ? computedMinH
        : FALLBACK_PAGE_HEIGHT_PX;

    const totalH = section.scrollHeight;
    if (totalH <= estimatedPageHeight * 1.08) {
      usingEstimatedPagination = false;
      return;
    }

    usingEstimatedPagination = true;
    totalPages = Math.max(1, Math.ceil(totalH / estimatedPageHeight));

    // Remove previous dividers if re-evaluating
    section.querySelectorAll('.docx-page-divider').forEach((el) => el.remove());

    for (let pageIdx = 2; pageIdx <= totalPages; pageIdx += 1) {
      const divider = document.createElement('div');
      divider.className = 'docx-page-divider';
      divider.style.top = `${Math.round((pageIdx - 1) * estimatedPageHeight)}px`;

      const label = document.createElement('span');
      label.textContent = t().pageBreakMarker(pageIdx);
      divider.appendChild(label);
      section.appendChild(divider);
    }
  };

  const updatePageCounter = () => {
    const sections = getPageSections();
    if (sections.length === 0) {
      totalPages = 1;
      currentPage = 1;
      pageBadge.textContent = 'P. 1/1';
      return;
    }

    if (usingEstimatedPagination && sections.length === 1) {
      const sectionRect = sections[0].getBoundingClientRect();
      const viewTop = pageScroll.getBoundingClientRect().top;
      const scrolledIntoSection = Math.max(0, viewTop - sectionRect.top + 80);
      const scaledPageHeight = estimatedPageHeight * zoom;
      currentPage = Math.min(
        totalPages,
        Math.max(1, Math.floor(scrolledIntoSection / Math.max(1, scaledPageHeight)) + 1),
      );
      pageBadge.textContent = `P. ${currentPage}/${totalPages}`;
      return;
    }

    totalPages = Math.max(1, sections.length);
    const viewTop = pageScroll.getBoundingClientRect().top;
    let activeIdx = 0;
    for (let i = 0; i < sections.length; i += 1) {
      if (sections[i].getBoundingClientRect().top - viewTop <= 140) {
        activeIdx = i;
      } else {
        break;
      }
    }
    currentPage = activeIdx + 1;
    pageBadge.textContent = `P. ${currentPage}/${totalPages}`;
  };

  const applyZoom = () => {
    const wrapper = pageBody.querySelector<HTMLElement>('.docx-word-wrapper');
    pageBody.style.transform = `scale(${zoom})`;
    pageBody.style.transformOrigin = 'top center';
    if (wrapper) {
      const naturalHeight = wrapper.offsetHeight;
      scaleCanvas.style.minHeight = `${Math.ceil(naturalHeight * zoom)}px`;
    }
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
  };

  const fitPageWidth = () => {
    const firstPage = pageBody.querySelector<HTMLElement>('section.docx-word');
    const pageWidth = firstPage?.offsetWidth || 794;
    const availWidth = Math.max(260, pageScroll.clientWidth - 40);
    zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, availWidth / pageWidth));
    applyZoom();
  };

  const updateModeButtons = () => {
    btnPageMode.classList.toggle('is-active-tab', mode === 'page');
    btnReaderMode.classList.toggle('is-active-tab', mode === 'reader');
    pageScroll.hidden = mode !== 'page';
    readerLayout.hidden = mode !== 'reader';
    zoomGroup.hidden = mode !== 'page';
    readerGroup.hidden = mode !== 'reader';
    onSelectionChange();
  };

  let headingElements: HTMLElement[] = [];
  const tocButtons = new Map<string, HTMLButtonElement>();

  const setActiveHeading = (id: string, text: string) => {
    activeHeadingText = text;
    for (const [key, btn] of tocButtons) {
      btn.classList.toggle('is-active', key === id);
    }
  };

  const ensureReaderLoaded = async () => {
    if (readerLoaded) return;
    readerLoaded = true;
    article.innerHTML = `<p class="muted">${t().loadingReader}</p>`;
    readerData = await loadReaderFallback();

    toc.innerHTML = '';
    tocButtons.clear();

    const tocTitle = document.createElement('p');
    tocTitle.className = 'docx-toc-title';
    tocTitle.textContent = t().sections;
    toc.appendChild(tocTitle);

    for (const heading of readerData.headings) {
      const itemBtn = document.createElement('button');
      itemBtn.type = 'button';
      itemBtn.className = 'docx-toc-item';
      itemBtn.style.paddingLeft = `${8 + Math.max(0, heading.level - 1) * 10}px`;
      itemBtn.textContent = heading.text;
      itemBtn.title = heading.text;
      itemBtn.addEventListener('click', () => {
        const target = article.querySelector<HTMLElement>(`#${CSS.escape(heading.id)}`);
        target?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        setActiveHeading(heading.id, heading.text);
      });
      tocButtons.set(heading.id, itemBtn);
      toc.appendChild(itemBtn);
    }

    btnToc.disabled = readerData.headings.length === 0;
    tocVisible = readerData.headings.length > 0;
    toc.hidden = !tocVisible;

    article.style.setProperty('--docx-font-size', `${readerFontSize}px`);
    article.innerHTML =
      readerData.html || `<p class="muted">${t().emptyDocx}</p>`;

    headingElements = Array.from(
      article.querySelectorAll<HTMLElement>('h1[id], h2[id], h3[id], h4[id], h5[id], h6[id]'),
    );
    if (readerData.headings[0]) {
      setActiveHeading(readerData.headings[0].id, readerData.headings[0].text);
    }
  };

  const onPageScroll = () => updatePageCounter();
  const onReaderScroll = () => {
    if (headingElements.length === 0) return;
    const containerTop = readerScroll.getBoundingClientRect().top;
    let current = headingElements[0];
    for (const el of headingElements) {
      if (el.getBoundingClientRect().top - containerTop <= 80) {
        current = el;
      } else {
        break;
      }
    }
    if (current?.id) {
      setActiveHeading(current.id, current.textContent?.trim() || activeHeadingText);
    }
  };

  const onPageWheel = (event: WheelEvent) => {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    const factor = event.deltaY < 0 ? 1.1 : 1 / 1.1;
    zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, zoom * factor));
    applyZoom();
  };

  const onReaderWheel = (event: WheelEvent) => {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    readerFontSize = Math.min(22, Math.max(11, readerFontSize + (event.deltaY < 0 ? 1 : -1)));
    article.style.setProperty('--docx-font-size', `${readerFontSize}px`);
    fontLabel.textContent = `${readerFontSize}px`;
  };

  pageScroll.addEventListener('scroll', onPageScroll, { passive: true });
  pageScroll.addEventListener('wheel', onPageWheel, { passive: false });
  readerScroll.addEventListener('scroll', onReaderScroll, { passive: true });
  readerScroll.addEventListener('wheel', onReaderWheel, { passive: false });

  btnPageMode.addEventListener('click', () => {
    mode = 'page';
    updateModeButtons();
    requestAnimationFrame(() => applyZoom());
  });

  btnReaderMode.addEventListener('click', () => {
    mode = 'reader';
    updateModeButtons();
    void ensureReaderLoaded();
  });

  btnZoomOut.addEventListener('click', () => {
    zoom = Math.max(MIN_ZOOM, zoom / 1.15);
    applyZoom();
  });

  btnZoomIn.addEventListener('click', () => {
    zoom = Math.min(MAX_ZOOM, zoom * 1.15);
    applyZoom();
  });

  btnFitWidth.addEventListener('click', () => fitPageWidth());

  btnToc.addEventListener('click', () => {
    tocVisible = !tocVisible;
    toc.hidden = !tocVisible;
  });

  btnFontDown.addEventListener('click', () => {
    readerFontSize = Math.max(11, readerFontSize - 1);
    article.style.setProperty('--docx-font-size', `${readerFontSize}px`);
    fontLabel.textContent = `${readerFontSize}px`;
  });

  btnFontUp.addEventListener('click', () => {
    readerFontSize = Math.min(22, readerFontSize + 1);
    article.style.setProperty('--docx-font-size', `${readerFontSize}px`);
    fontLabel.textContent = `${readerFontSize}px`;
  });

  updateModeButtons();
  requestAnimationFrame(() => {
    applyVisualPageDividers();
    fitPageWidth();
    updatePageCounter();
  });

  return {
    getReferenceContext(): string {
      if (mode === 'reader') {
        return t().refDocxSection(doc.fileName, activeHeadingText, doc.path);
      }
      return t().refDocxPage(doc.fileName, currentPage, totalPages, doc.path);
    },
    getSelectedText(): string {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed) return '';
      const activeContainer = mode === 'page' ? pageBody : article;
      if (
        !activeContainer.contains(sel.anchorNode) &&
        !activeContainer.contains(sel.focusNode)
      ) {
        return '';
      }
      return sel.toString().trim();
    },
    destroy(): void {
      pageScroll.removeEventListener('scroll', onPageScroll);
      pageScroll.removeEventListener('wheel', onPageWheel);
      readerScroll.removeEventListener('scroll', onReaderScroll);
      readerScroll.removeEventListener('wheel', onReaderWheel);
    },
  };
}
