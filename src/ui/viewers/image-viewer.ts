import type { DocumentMeta } from '../../shared/types.js';
import type { ActiveViewerHandle } from './viewer-types.js';

const MIN_SCALE = 0.1;
const MAX_SCALE = 8;

export function mountImageViewer(
  stage: HTMLElement,
  controls: HTMLElement,
  doc: DocumentMeta,
  bytes: Uint8Array,
  mimeType: string,
): ActiveViewerHandle {
  stage.innerHTML = '';
  controls.innerHTML = '';

  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mimeType });
  const objectUrl = URL.createObjectURL(blob);

  const viewport = document.createElement('div');
  viewport.className = 'image-viewport';

  const img = document.createElement('img');
  img.alt = doc.fileName;
  img.draggable = false;
  img.src = objectUrl;
  viewport.appendChild(img);
  stage.appendChild(viewport);

  let scale = 1;
  let offsetX = 0;
  let offsetY = 0;
  let naturalWidth = 0;
  let naturalHeight = 0;
  let isDragging = false;
  let dragStartX = 0;
  let dragStartY = 0;

  // Build toolbar controls
  const group = document.createElement('div');
  group.className = 'control-group';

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
  btnFit.title = 'Ajustar a pantalla';

  const btnActual = document.createElement('button');
  btnActual.type = 'button';
  btnActual.textContent = '1:1';
  btnActual.title = 'Tamaño real (100%)';

  group.append(btnZoomOut, zoomLabel, btnZoomIn, btnFit, btnActual);
  controls.appendChild(group);

  const applyTransform = () => {
    img.style.transform = `translate(${offsetX}px, ${offsetY}px) scale(${scale})`;
    zoomLabel.textContent = `${Math.round(scale * 100)}%`;
  };

  const fitToViewport = () => {
    if (!naturalWidth || !naturalHeight) return;
    const rect = viewport.getBoundingClientRect();
    const pad = 24;
    const availW = Math.max(80, rect.width - pad);
    const availH = Math.max(80, rect.height - pad);
    scale = Math.min(availW / naturalWidth, availH / naturalHeight, 1);
    offsetX = 0;
    offsetY = 0;
    applyTransform();
  };

  const setZoom = (nextScale: number) => {
    scale = Math.min(MAX_SCALE, Math.max(MIN_SCALE, nextScale));
    applyTransform();
  };

  img.addEventListener('load', () => {
    naturalWidth = img.naturalWidth || 1;
    naturalHeight = img.naturalHeight || 1;
    fitToViewport();
  });

  btnZoomOut.addEventListener('click', () => setZoom(scale / 1.25));
  btnZoomIn.addEventListener('click', () => setZoom(scale * 1.25));
  btnFit.addEventListener('click', () => fitToViewport());
  btnActual.addEventListener('click', () => {
    offsetX = 0;
    offsetY = 0;
    setZoom(1);
  });

  const onWheel = (event: WheelEvent) => {
    event.preventDefault();
    const factor = event.deltaY < 0 ? 1.15 : 1 / 1.15;
    setZoom(scale * factor);
  };

  const onPointerDown = (event: PointerEvent) => {
    if (event.button !== 0) return;
    isDragging = true;
    dragStartX = event.clientX - offsetX;
    dragStartY = event.clientY - offsetY;
    viewport.classList.add('is-dragging');
    viewport.setPointerCapture(event.pointerId);
  };

  const onPointerMove = (event: PointerEvent) => {
    if (!isDragging) return;
    offsetX = event.clientX - dragStartX;
    offsetY = event.clientY - dragStartY;
    applyTransform();
  };

  const onPointerUp = (event: PointerEvent) => {
    if (!isDragging) return;
    isDragging = false;
    viewport.classList.remove('is-dragging');
    if (viewport.hasPointerCapture(event.pointerId)) {
      viewport.releasePointerCapture(event.pointerId);
    }
  };

  viewport.addEventListener('wheel', onWheel, { passive: false });
  viewport.addEventListener('pointerdown', onPointerDown);
  viewport.addEventListener('pointermove', onPointerMove);
  viewport.addEventListener('pointerup', onPointerUp);
  viewport.addEventListener('pointercancel', onPointerUp);

  return {
    getReferenceContext(): string {
      const dims =
        naturalWidth && naturalHeight ? ` (${naturalWidth}×${naturalHeight}px)` : '';
      return `Referencia de imagen: "${doc.fileName}"${dims}\nRuta: ${doc.path}\nZoom actual: ${Math.round(scale * 100)}%`;
    },
    getSelectedText(): string {
      return '';
    },
    destroy(): void {
      viewport.removeEventListener('wheel', onWheel);
      viewport.removeEventListener('pointerdown', onPointerDown);
      viewport.removeEventListener('pointermove', onPointerMove);
      viewport.removeEventListener('pointerup', onPointerUp);
      viewport.removeEventListener('pointercancel', onPointerUp);
      URL.revokeObjectURL(objectUrl);
    },
  };
}
