import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import { APP_NAME, APP_VERSION } from '../shared/constants.js';
import type { DocumentMeta, ViewerToolPayload } from '../shared/types.js';
import { DocViewerMcpClient } from './bridge/mcp-client.js';
import { mountDocxViewer } from './viewers/docx-viewer.js';
import { mountImageViewer } from './viewers/image-viewer.js';
import { renderLauncherView } from './viewers/launcher-view.js';
import { mountPdfViewer } from './viewers/pdf-viewer.js';
import { mountPptxViewer } from './viewers/pptx-viewer.js';
import type { ActiveViewerHandle } from './viewers/viewer-types.js';

const stageEl = document.getElementById('stage')!;
const controlsEl = document.getElementById('viewer-controls')!;
const docTitleEl = document.getElementById('doc-title')!;
const docMetaEl = document.getElementById('doc-meta')!;
const docBadgeEl = document.getElementById('doc-badge')!;
const btnHome = document.getElementById('btn-home') as HTMLButtonElement;
const btnSendSelection = document.getElementById('btn-send-selection') as HTMLButtonElement;
const btnAttachRef = document.getElementById('btn-attach-ref') as HTMLButtonElement;
const btnClearContext = document.getElementById('btn-clear-context') as HTMLButtonElement;
const toastEl = document.getElementById('toast')!;

const app = new App({ name: APP_NAME, version: APP_VERSION }, {});
const client = new DocViewerMcpClient(app);

let activeViewer: ActiveViewerHandle | null = null;
let currentDocument: DocumentMeta | null = null;
let contextAttached = false;
let loadSequence = 0;
let toastTimer: number | undefined;

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
}

function showToast(message: string, isError = false): void {
  window.clearTimeout(toastTimer);
  toastEl.textContent = message;
  toastEl.classList.toggle('is-error', isError);
  toastEl.hidden = false;
  toastTimer = window.setTimeout(() => {
    toastEl.hidden = true;
  }, 3000);
}

function showLoading(label: string, withProgress = false): {
  setProgress: (loaded: number, total: number) => void;
} {
  stageEl.innerHTML = '';
  const card = document.createElement('div');
  card.className = 'state-card';

  const spinner = document.createElement('div');
  spinner.className = 'spinner';

  const text = document.createElement('p');
  text.className = 'muted';
  text.textContent = label;

  card.append(spinner, text);

  let fill: HTMLDivElement | null = null;
  if (withProgress) {
    const track = document.createElement('div');
    track.className = 'progress-bar-track';
    fill = document.createElement('div');
    fill.className = 'progress-bar-fill';
    track.appendChild(fill);
    card.appendChild(track);
  }

  stageEl.appendChild(card);

  return {
    setProgress(loaded: number, total: number) {
      if (!fill || total <= 0) return;
      const pct = Math.min(100, Math.round((loaded / total) * 100));
      fill.style.width = `${pct}%`;
      text.textContent = `${label} (${pct}%)`;
    },
  };
}

function showError(message: string): void {
  controlsEl.innerHTML = '';
  stageEl.innerHTML = '';
  const card = document.createElement('div');
  card.className = 'state-card';

  const box = document.createElement('div');
  box.className = 'error-box';

  const title = document.createElement('strong');
  title.textContent = 'No se pudo mostrar el documento';

  const detail = document.createElement('p');
  detail.style.margin = '6px 0 0';
  detail.textContent = message;

  box.append(title, detail);
  card.appendChild(box);
  stageEl.appendChild(card);
}

function clearActiveViewer(): void {
  if (activeViewer) {
    activeViewer.destroy();
    activeViewer = null;
  }
  currentDocument = null;
}

function refreshContextButtons(): void {
  const canContext = client.canUpdateModelContext() && currentDocument !== null;
  const selectedText = activeViewer?.getSelectedText() ?? '';

  btnAttachRef.hidden = !canContext;
  btnSendSelection.hidden = !(canContext && selectedText.length > 0);
  btnClearContext.hidden = !(canContext && contextAttached);
}

function setHeaderForLauncher(): void {
  btnHome.hidden = true;
  docBadgeEl.hidden = true;
  docTitleEl.textContent = APP_NAME;
  docMetaEl.textContent = '';
  refreshContextButtons();
}

function setHeaderForDocument(doc: DocumentMeta): void {
  btnHome.hidden = false;
  docBadgeEl.hidden = false;
  docBadgeEl.textContent = doc.kind.toUpperCase();
  docTitleEl.textContent = doc.fileName;
  docTitleEl.title = doc.path;
  docMetaEl.textContent = formatBytes(doc.sizeBytes);
  refreshContextButtons();
}

async function openLauncher(): Promise<void> {
  const seq = ++loadSequence;
  clearActiveViewer();
  setHeaderForLauncher();
  showLoading('Cargando documentos recientes…');

  try {
    const data = await client.getRecentDocuments();
    if (seq !== loadSequence) return;
    renderLauncherView(stageEl, controlsEl, {
      recent: data.recent,
      allowedRoots: data.allowedRoots,
      onOpenPath: (targetPath) => void openByPath(targetPath),
    });
  } catch (error) {
    if (seq !== loadSequence) return;
    showError(error instanceof Error ? error.message : String(error));
  }
}

async function openByPath(targetPath: string): Promise<void> {
  const seq = ++loadSequence;
  showLoading(`Abriendo ${targetPath}…`);
  try {
    const payload = await client.openLocalPath(targetPath);
    if (seq !== loadSequence) return;
    await renderPayload(payload);
  } catch (error) {
    if (seq !== loadSequence) return;
    showError(error instanceof Error ? error.message : String(error));
  }
}

async function renderPayload(payload: ViewerToolPayload): Promise<void> {
  const seq = ++loadSequence;
  clearActiveViewer();

  if (payload.mode === 'launcher') {
    setHeaderForLauncher();
    renderLauncherView(stageEl, controlsEl, {
      recent: payload.recent,
      allowedRoots: payload.allowedRoots,
      onOpenPath: (targetPath) => void openByPath(targetPath),
    });
    return;
  }

  const doc = payload.document;
  currentDocument = doc;
  setHeaderForDocument(doc);

  try {
    if (doc.kind === 'docx') {
      const loader = showLoading(`Cargando "${doc.fileName}"…`, true);
      const { bytes } = await client.readBinaryDocument(doc.path, (loaded, total) => {
        if (seq === loadSequence) {
          loader.setProgress(loaded, total);
        }
      });
      if (seq !== loadSequence) return;

      showLoading(`Renderizando hojas de "${doc.fileName}"…`);
      activeViewer = await mountDocxViewer(stageEl, controlsEl, {
        doc,
        bytes,
        loadReaderFallback: () => client.readDocx(doc.path),
        onSelectionChange: refreshContextButtons,
      });
      refreshContextButtons();
      return;
    }

    if (doc.kind === 'pptx') {
      showLoading(`Preparando presentación "${doc.fileName}"…`);
      const prep = await client.preparePptx(doc.path);
      if (seq !== loadSequence) return;

      if (prep.renderMode === 'pdf') {
        const loader = showLoading(`Cargando diapositivas en alta fidelidad…`, true);
        const { bytes } = await client.readPptxCachedPdf(doc.path, (loaded, total) => {
          if (seq === loadSequence) {
            loader.setProgress(loaded, total);
          }
        });
        if (seq !== loadSequence) return;

        showLoading(`Renderizando diapositivas de "${doc.fileName}"…`);
        activeViewer = await mountPdfViewer(
          stageEl,
          controlsEl,
          doc,
          bytes,
          refreshContextButtons,
          {
            label: 'PPTX',
            unitLabel: 'Diapositiva',
            notesByPage: prep.notesBySlide,
          },
        );
        refreshContextButtons();
        return;
      }

      const loader = showLoading(`Cargando "${doc.fileName}"…`, true);
      const { bytes } = await client.readBinaryDocument(doc.path, (loaded, total) => {
        if (seq === loadSequence) {
          loader.setProgress(loaded, total);
        }
      });
      if (seq !== loadSequence) return;

      showLoading(`Renderizando diapositivas de "${doc.fileName}"…`);
      activeViewer = await mountPptxViewer(
        stageEl,
        controlsEl,
        doc,
        bytes,
        prep.notesBySlide,
        refreshContextButtons,
      );
      refreshContextButtons();
      return;
    }

    const loader = showLoading(`Cargando "${doc.fileName}"…`, true);
    const { bytes, mimeType } = await client.readBinaryDocument(doc.path, (loaded, total) => {
      if (seq === loadSequence) {
        loader.setProgress(loaded, total);
      }
    });
    if (seq !== loadSequence) return;

    if (doc.kind === 'image') {
      activeViewer = mountImageViewer(stageEl, controlsEl, doc, bytes, mimeType);
      refreshContextButtons();
      return;
    }

    if (doc.kind === 'pdf') {
      showLoading(`Renderizando PDF "${doc.fileName}"…`);
      activeViewer = await mountPdfViewer(
        stageEl,
        controlsEl,
        doc,
        bytes,
        refreshContextButtons,
      );
      refreshContextButtons();
    }
  } catch (error) {
    if (seq !== loadSequence) return;
    showError(error instanceof Error ? error.message : String(error));
  }
}

// Toolbar actions
btnHome.addEventListener('click', () => void openLauncher());

btnSendSelection.addEventListener('click', async () => {
  if (!activeViewer || !currentDocument) return;
  const selected = activeViewer.getSelectedText();
  if (!selected) return;

  const ref = activeViewer.getReferenceContext();
  const payload = `${ref}\n\nFragmento seleccionado:\n"""\n${selected}\n"""`;

  try {
    await client.attachContext(payload);
    contextAttached = true;
    refreshContextButtons();
    showToast('Texto seleccionado adjuntado a tu próximo mensaje');
  } catch (error) {
    showToast(error instanceof Error ? error.message : 'No se pudo adjuntar el contexto', true);
  }
});

btnAttachRef.addEventListener('click', async () => {
  if (!activeViewer || !currentDocument) return;
  const ref = activeViewer.getReferenceContext();

  try {
    await client.attachContext(ref);
    contextAttached = true;
    refreshContextButtons();
    showToast('Referencia del documento adjuntada a tu próximo mensaje');
  } catch (error) {
    showToast(error instanceof Error ? error.message : 'No se pudo adjuntar el contexto', true);
  }
});

btnClearContext.addEventListener('click', async () => {
  try {
    await client.clearContext();
    contextAttached = false;
    refreshContextButtons();
    showToast('Contexto adjunto eliminado');
  } catch (error) {
    showToast(error instanceof Error ? error.message : 'No se pudo quitar el contexto', true);
  }
});

document.addEventListener('selectionchange', () => {
  refreshContextButtons();
});

// Register MCP App handlers BEFORE connect() so no initial notification is missed.
app.ontoolinput = ({ arguments: args }) => {
  const pathArg = typeof args?.path === 'string' ? args.path : '';
  showLoading(pathArg ? `Abriendo ${pathArg}…` : 'Abriendo Doc Viewer…');
};

app.ontoolresult = (result) => {
  if (result.isError) {
    const text = result.content?.find((item) => item.type === 'text' && 'text' in item)?.text;
    showError(text ?? 'La herramienta devolvió un error.');
    return;
  }

  if (result.structuredContent) {
    void renderPayload(result.structuredContent as unknown as ViewerToolPayload);
  } else {
    void openLauncher();
  }
};

app.ontoolcancelled = () => {
  showError('La carga del documento fue cancelada.');
};

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
};

async function bootstrap(): Promise<void> {
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) {
    applyDocumentTheme(ctx.theme);
  }
  if (ctx?.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
  refreshContextButtons();
}

void bootstrap();
