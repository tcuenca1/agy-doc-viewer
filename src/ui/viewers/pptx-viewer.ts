import JSZip from 'jszip';
import type { DocumentMeta } from '../../shared/types.js';
import type { ActiveViewerHandle } from './viewer-types.js';

const EMU_PER_PX = 9525; // 914400 EMU/inch / 96 px/inch
const DEFAULT_SLIDE_W = 960;
const DEFAULT_SLIDE_H = 540;
const MIN_ZOOM = 0.4;
const MAX_ZOOM = 2.5;

interface ParsedSlide {
  index: number;
  xmlPath: string;
  relsPath: string;
}

function resolveRelativeZipPath(baseFile: string, target: string): string {
  const baseDir = baseFile.split('/').slice(0, -1);
  const parts = target.replace(/\\/g, '/').split('/');
  const stack = [...baseDir];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') {
      stack.pop();
    } else {
      stack.push(part);
    }
  }
  return stack.join('/');
}

function guessImageMime(fileName: string): string {
  const ext = fileName.toLowerCase().split('.').pop();
  switch (ext) {
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    case 'gif':
      return 'image/gif';
    case 'webp':
      return 'image/webp';
    case 'svg':
      return 'image/svg+xml';
    default:
      return 'image/png';
  }
}

function getElementsByLocalName(root: Element | Document, localName: string): Element[] {
  const result: Element[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i += 1) {
    const el = all[i];
    if (el.localName === localName) {
      result.push(el);
    }
  }
  return result;
}

function getDirectChildByLocalName(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.children.length; i += 1) {
    if (parent.children[i].localName === localName) {
      return parent.children[i];
    }
  }
  return null;
}

function readTransformBox(node: Element): { x: number; y: number; w: number; h: number } | null {
  const xfrm = getElementsByLocalName(node, 'xfrm')[0];
  if (!xfrm) return null;
  const off = getDirectChildByLocalName(xfrm, 'off');
  const ext = getDirectChildByLocalName(xfrm, 'ext');
  if (!off || !ext) return null;
  const x = Number(off.getAttribute('x') ?? 0) / EMU_PER_PX;
  const y = Number(off.getAttribute('y') ?? 0) / EMU_PER_PX;
  const w = Number(ext.getAttribute('cx') ?? 0) / EMU_PER_PX;
  const h = Number(ext.getAttribute('cy') ?? 0) / EMU_PER_PX;
  if (w <= 0 || h <= 0) return null;
  return { x, y, w, h };
}

function readSolidColor(node: Element | null): string | null {
  if (!node) return null;
  const solidFill = getDirectChildByLocalName(node, 'solidFill');
  if (!solidFill) return null;
  const srgb = getDirectChildByLocalName(solidFill, 'srgbClr');
  const val = srgb?.getAttribute('val');
  return val ? `#${val}` : null;
}

async function parseRels(zip: JSZip, relsPath: string): Promise<Map<string, string>> {
  const map = new Map<string, string>();
  const file = zip.files[relsPath];
  if (!file) return map;
  const xml = await file.async('text');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  for (const rel of getElementsByLocalName(doc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) {
      map.set(id, target);
    }
  }
  return map;
}

export async function mountPptxViewer(
  stage: HTMLElement,
  controls: HTMLElement,
  doc: DocumentMeta,
  bytes: Uint8Array,
  notesBySlide: Record<string, string>,
  onSelectionChange: () => void,
): Promise<ActiveViewerHandle> {
  stage.innerHTML = '';
  controls.innerHTML = '';

  const zip = await JSZip.loadAsync(bytes);
  const parser = new DOMParser();

  // Determine slide size and canonical slide ordering
  let slideW = DEFAULT_SLIDE_W;
  let slideH = DEFAULT_SLIDE_H;
  const slides: ParsedSlide[] = [];

  const presFile = zip.files['ppt/presentation.xml'];
  if (presFile) {
    const presXml = await presFile.async('text');
    const presDoc = parser.parseFromString(presXml, 'application/xml');
    const sldSz = getElementsByLocalName(presDoc, 'sldSz')[0];
    if (sldSz) {
      const cx = Number(sldSz.getAttribute('cx') ?? 0);
      const cy = Number(sldSz.getAttribute('cy') ?? 0);
      if (cx > 0 && cy > 0) {
        slideW = cx / EMU_PER_PX;
        slideH = cy / EMU_PER_PX;
      }
    }

    const presRels = await parseRels(zip, 'ppt/_rels/presentation.xml.rels');
    const sldIds = getElementsByLocalName(presDoc, 'sldId');
    let idx = 0;
    for (const sldId of sldIds) {
      const rId =
        sldId.getAttribute('r:id') ??
        sldId.getAttributeNS(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'id',
        );
      if (!rId) continue;
      const target = presRels.get(rId);
      if (!target) continue;
      const xmlPath = resolveRelativeZipPath('ppt/presentation.xml', target);
      const baseName = xmlPath.split('/').pop() ?? '';
      const relsPath = `ppt/slides/_rels/${baseName}.rels`;
      if (zip.files[xmlPath]) {
        idx += 1;
        slides.push({ index: idx, xmlPath, relsPath });
      }
    }
  }

  // Fallback if presentation.xml lacked ordered sldIds
  if (slides.length === 0) {
    const fallbackFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
        const nb = Number(b.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
        return na - nb;
      });
    fallbackFiles.forEach((xmlPath, i) => {
      const baseName = xmlPath.split('/').pop() ?? '';
      slides.push({
        index: i + 1,
        xmlPath,
        relsPath: `ppt/slides/_rels/${baseName}.rels`,
      });
    });
  }

  const totalSlides = Math.max(1, slides.length);
  let currentSlide = Math.min(Math.max(1, doc.initialPage ?? 1), totalSlides);
  let zoom = 1;
  let showNotes = Object.keys(notesBySlide).length > 0;

  // --- Controls ---
  const navGroup = document.createElement('div');
  navGroup.className = 'control-group';

  const btnPrev = document.createElement('button');
  btnPrev.type = 'button';
  btnPrev.textContent = '‹';
  btnPrev.title = 'Diapositiva anterior';

  const slideInput = document.createElement('input');
  slideInput.type = 'number';
  slideInput.min = '1';
  slideInput.max = String(totalSlides);
  slideInput.value = String(currentSlide);
  slideInput.className = 'page-input';
  slideInput.setAttribute('aria-label', 'Diapositiva actual');

  const slideTotalLabel = document.createElement('span');
  slideTotalLabel.className = 'control-label';
  slideTotalLabel.textContent = `/ ${totalSlides}`;

  const btnNext = document.createElement('button');
  btnNext.type = 'button';
  btnNext.textContent = '›';
  btnNext.title = 'Siguiente diapositiva';

  navGroup.append(btnPrev, slideInput, slideTotalLabel, btnNext);

  const zoomGroup = document.createElement('div');
  zoomGroup.className = 'control-group';

  const btnZoomOut = document.createElement('button');
  btnZoomOut.type = 'button';
  btnZoomOut.textContent = '−';
  btnZoomOut.title = 'Alejar';

  const zoomLabel = document.createElement('span');
  zoomLabel.className = 'control-label';
  zoomLabel.textContent = '100%';

  const btnZoomIn = document.createElement('button');
  btnZoomIn.type = 'button';
  btnZoomIn.textContent = '+';
  btnZoomIn.title = 'Acercar';

  const btnFit = document.createElement('button');
  btnFit.type = 'button';
  btnFit.textContent = 'Ajustar';
  btnFit.title = 'Ajustar diapositiva a pantalla';

  const btnNotes = document.createElement('button');
  btnNotes.type = 'button';
  btnNotes.textContent = 'Notas';
  btnNotes.title = 'Mostrar u ocultar notas del orador';
  btnNotes.disabled = Object.keys(notesBySlide).length === 0;

  zoomGroup.append(btnZoomOut, zoomLabel, btnZoomIn, btnFit, btnNotes);
  controls.append(navGroup, zoomGroup);

  // --- Layout ---
  const wrapper = document.createElement('div');
  wrapper.className = 'pptx-wrapper';

  const viewportEl = document.createElement('div');
  viewportEl.className = 'pptx-viewport';

  const slideOuter = document.createElement('div');
  slideOuter.className = 'pptx-slide-outer';

  const slideCanvas = document.createElement('div');
  slideCanvas.className = 'pptx-slide';
  slideCanvas.style.width = `${slideW}px`;
  slideCanvas.style.height = `${slideH}px`;

  slideOuter.appendChild(slideCanvas);
  viewportEl.appendChild(slideOuter);

  const notesBar = document.createElement('aside');
  notesBar.className = 'speaker-notes-bar';
  notesBar.hidden = true;

  wrapper.append(viewportEl, notesBar);
  stage.appendChild(wrapper);

  const applyZoom = () => {
    slideCanvas.style.transform = `scale(${zoom})`;
    slideCanvas.style.transformOrigin = 'top left';
    slideOuter.style.width = `${Math.ceil(slideW * zoom)}px`;
    slideOuter.style.height = `${Math.ceil(slideH * zoom)}px`;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
  };

  const fitSlide = () => {
    const availW = Math.max(240, viewportEl.clientWidth - 40);
    const availH = Math.max(180, viewportEl.clientHeight - 40);
    zoom = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Math.min(availW / slideW, availH / slideH)));
    applyZoom();
  };

  const updateNotesPanel = () => {
    const noteText = notesBySlide[String(currentSlide)];
    if (showNotes && noteText) {
      notesBar.hidden = false;
      notesBar.innerHTML = '';
      const heading = document.createElement('div');
      heading.className = 'speaker-notes-title';
      heading.textContent = `Notas del orador — Diapositiva ${currentSlide}`;
      const body = document.createElement('p');
      body.className = 'speaker-notes-text';
      body.textContent = noteText;
      notesBar.append(heading, body);
    } else {
      notesBar.hidden = true;
    }
  };

  const renderSlide = async (slideNum: number) => {
    currentSlide = Math.min(Math.max(1, slideNum), totalSlides);
    slideInput.value = String(currentSlide);
    btnPrev.disabled = currentSlide <= 1;
    btnNext.disabled = currentSlide >= totalSlides;

    slideCanvas.innerHTML = '';
    slideCanvas.style.backgroundColor = '#ffffff';

    const slideMeta = slides[currentSlide - 1];
    if (!slideMeta) {
      slideCanvas.innerHTML = '<div class="pptx-empty">No se encontraron diapositivas en esta presentación.</div>';
      updateNotesPanel();
      return;
    }

    const slideXml = await zip.files[slideMeta.xmlPath].async('text');
    const slideDoc = parser.parseFromString(slideXml, 'application/xml');
    const slideRels = await parseRels(zip, slideMeta.relsPath);

    // Background color
    const bgPr = getElementsByLocalName(slideDoc, 'bgPr')[0] ?? null;
    const bgColor = readSolidColor(bgPr);
    if (bgColor) {
      slideCanvas.style.backgroundColor = bgColor;
    }

    const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
    if (!spTree) {
      updateNotesPanel();
      return;
    }

    for (let i = 0; i < spTree.children.length; i += 1) {
      const child = spTree.children[i];

      // Text & shape elements (<p:sp>)
      if (child.localName === 'sp') {
        const box = readTransformBox(child);
        if (!box) continue;

        const el = document.createElement('div');
        el.className = 'pptx-shape';
        el.style.left = `${box.x}px`;
        el.style.top = `${box.y}px`;
        el.style.width = `${box.w}px`;
        el.style.height = `${box.h}px`;

        const spPr = getDirectChildByLocalName(child, 'spPr');
        const fillColor = readSolidColor(spPr);
        if (fillColor) {
          el.style.backgroundColor = fillColor;
        }

        const txBody = getDirectChildByLocalName(child, 'txBody');
        if (txBody) {
          const paragraphs = getElementsByLocalName(txBody, 'p');
          for (const p of paragraphs) {
            const pEl = document.createElement('p');
            pEl.className = 'pptx-paragraph';

            const pPr = getDirectChildByLocalName(p, 'pPr');
            const align = pPr?.getAttribute('algn');
            if (align === 'ctr') pEl.style.textAlign = 'center';
            else if (align === 'r') pEl.style.textAlign = 'right';
            else if (align === 'just') pEl.style.textAlign = 'justify';

            const hasBullet =
              pPr &&
              (getDirectChildByLocalName(pPr, 'buChar') ||
                getDirectChildByLocalName(pPr, 'buAutoNum'));

            const runs = getElementsByLocalName(p, 'r');
            let textAccum = '';
            for (const run of runs) {
              const tNode = getDirectChildByLocalName(run, 't');
              const text = tNode?.textContent ?? '';
              if (!text) continue;
              textAccum += text;

              const span = document.createElement('span');
              span.textContent = text;

              const rPr = getDirectChildByLocalName(run, 'rPr');
              if (rPr) {
                const sz = Number(rPr.getAttribute('sz') ?? 0);
                if (sz > 0) {
                  // OOXML sz is in 1/100th of a point; 1pt = 1.333px
                  span.style.fontSize = `${(sz / 100) * 1.333}px`;
                }
                if (rPr.getAttribute('b') === '1') span.style.fontWeight = '700';
                if (rPr.getAttribute('i') === '1') span.style.fontStyle = 'italic';
                if (rPr.getAttribute('u') && rPr.getAttribute('u') !== 'none') {
                  span.style.textDecoration = 'underline';
                }
                const runColor = readSolidColor(rPr);
                if (runColor) span.style.color = runColor;
              }
              pEl.appendChild(span);
            }

            if (textAccum.trim()) {
              if (hasBullet) {
                pEl.classList.add('has-bullet');
              }
              el.appendChild(pEl);
            }
          }
        }

        if (el.childNodes.length > 0 || fillColor) {
          slideCanvas.appendChild(el);
        }
        continue;
      }

      // Embedded images (<p:pic>)
      if (child.localName === 'pic') {
        const box = readTransformBox(child);
        if (!box) continue;

        const blip = getElementsByLocalName(child, 'blip')[0];
        const rEmbed =
          blip?.getAttribute('r:embed') ??
          blip?.getAttributeNS(
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            'embed',
          );
        if (!rEmbed) continue;

        const target = slideRels.get(rEmbed);
        if (!target) continue;

        const mediaPath = resolveRelativeZipPath(slideMeta.xmlPath, target);
        const mediaFile = zip.files[mediaPath];
        if (!mediaFile) continue;

        const base64 = await mediaFile.async('base64');
        const img = document.createElement('img');
        img.className = 'pptx-image';
        img.src = `data:${guessImageMime(mediaPath)};base64,${base64}`;
        img.alt = '';
        img.style.left = `${box.x}px`;
        img.style.top = `${box.y}px`;
        img.style.width = `${box.w}px`;
        img.style.height = `${box.h}px`;
        slideCanvas.appendChild(img);
        continue;
      }

      // Tables (<p:graphicFrame> with <a:tbl>)
      if (child.localName === 'graphicFrame') {
        const tbl = getElementsByLocalName(child, 'tbl')[0];
        const box = readTransformBox(child);
        if (!tbl || !box) continue;

        const tableEl = document.createElement('table');
        tableEl.className = 'pptx-table';
        tableEl.style.left = `${box.x}px`;
        tableEl.style.top = `${box.y}px`;
        tableEl.style.width = `${box.w}px`;

        const rows = getElementsByLocalName(tbl, 'tr');
        for (const row of rows) {
          const tr = document.createElement('tr');
          const cells = getElementsByLocalName(row, 'tc');
          for (const cell of cells) {
            const td = document.createElement('td');
            const texts = getElementsByLocalName(cell, 't')
              .map((t) => t.textContent ?? '')
              .join(' ')
              .trim();
            td.textContent = texts;
            tr.appendChild(td);
          }
          tableEl.appendChild(tr);
        }
        slideCanvas.appendChild(tableEl);
      }
    }

    updateNotesPanel();
    onSelectionChange();
  };

  btnPrev.addEventListener('click', () => void renderSlide(currentSlide - 1));
  btnNext.addEventListener('click', () => void renderSlide(currentSlide + 1));
  btnZoomOut.addEventListener('click', () => {
    zoom = Math.max(MIN_ZOOM, zoom / 1.15);
    applyZoom();
  });
  btnZoomIn.addEventListener('click', () => {
    zoom = Math.min(MAX_ZOOM, zoom * 1.15);
    applyZoom();
  });
  btnFit.addEventListener('click', () => fitSlide());
  btnNotes.addEventListener('click', () => {
    showNotes = !showNotes;
    updateNotesPanel();
  });

  slideInput.addEventListener('change', () => {
    const parsed = Number.parseInt(slideInput.value, 10);
    if (Number.isFinite(parsed)) {
      void renderSlide(parsed);
    } else {
      slideInput.value = String(currentSlide);
    }
  });

  const onKeyDown = (event: KeyboardEvent) => {
    if (document.activeElement === slideInput) return;
    if (event.key === 'ArrowRight' || event.key === 'PageDown') {
      if (currentSlide < totalSlides) void renderSlide(currentSlide + 1);
    } else if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
      if (currentSlide > 1) void renderSlide(currentSlide - 1);
    }
  };
  window.addEventListener('keydown', onKeyDown);

  await renderSlide(currentSlide);
  requestAnimationFrame(() => fitSlide());

  return {
    getReferenceContext(): string {
      return `Referencia PPTX: "${doc.fileName}" — Diapositiva ${currentSlide} de ${totalSlides}\nRuta: ${doc.path}`;
    },
    getSelectedText(): string {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed) return '';
      if (!wrapper.contains(sel.anchorNode) && !wrapper.contains(sel.focusNode)) {
        return '';
      }
      return sel.toString().trim();
    },
    destroy(): void {
      window.removeEventListener('keydown', onKeyDown);
    },
  };
}
