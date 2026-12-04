import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import { APP_NAME, APP_VERSION } from '../shared/constants.js';
import type { DocumentMeta, UiLanguage, ViewerToolPayload } from '../shared/types.js';
import { DocViewerMcpClient } from './bridge/mcp-client.js';
import { getLanguage, setLanguage, t } from './i18n.js';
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
const btnLang = document.getElementById('btn-lang') as HTMLButtonElement;
const toastEl = document.getElementById('toast')!;

const app = new App({ name: APP_NAME, version: APP_VERSION }, {});
const client = new DocViewerMcpClient(app);

let activeViewer: ActiveViewerHandle | null = null;
let currentDocument: DocumentMeta | null = null;
let lastPayload: ViewerToolPayload | null = null;
let cachedSelectionText = '';
let contextAttached = false;
let loadSequence = 0;
let toastTimer: number | undefined;

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MiB`;
}

function applyToolbarLabels(): void {
  const s = t();
  btnHome.title = s.homeTitle;
  btnSendSelection.title = s.sendSelectionTitle;
  btnAttachRef.textContent = s.attachRef;
  btnAttachRef.title = s.attachRefTitle;
  btnClearContext.title = s.clearContextTitle;
  btnLang.textContent = getLanguage().toUpperCase();
  btnLang.title = s.langToggleTitle;
  refreshContextButtons();
}

function showToast(message: string, isError = false): void {
  window.clearTimeout(toastTimer);
  toastEl.textContent = message;
  toastEl.classList.toggle('is-error', isError);
  toastEl.hidden = false;
  toastTimer = window.setTimeout(() => {
    toastEl.hidden = true;
  }, 3200);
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
  btnHome.hidden = false;

  const card = document.createElement('div');
  card.className = 'state-card';

  const box = document.createElement('div');
  box.className = 'error-box';

  const title = document.createElement('strong');
  title.textContent = t().errorTitle;

  const detail = document.createElement('p');
  detail.style.margin = '6px 0 0';
  detail.textContent = message;

  const actions = document.createElement('div');
  actions.style.marginTop = '12px';

  const backBtn = document.createElement('button');
  backBtn.type = 'button';
  backBtn.className = 'action-btn';
  backBtn.textContent = t().backToLauncher;
  backBtn.addEventListener('click', () => void openLauncher());

  actions.appendChild(backBtn);
  box.append(title, detail, actions);
  card.appendChild(box);
  stageEl.appendChild(card);
}

function clearActiveViewer(): void {
  if (activeViewer) {
    activeViewer.destroy();
    activeViewer = null;
  }
  currentDocument = null;
  cachedSelectionText = '';
}

function refreshContextButtons(): void {
  const canContext = client.canUpdateModelContext() && currentDocument !== null;
  const liveSelected = activeViewer?.getSelectedText() ?? '';
  if (liveSelected.length > 0) {
    cachedSelectionText = liveSelected;
  } else {
    cachedSelectionText = '';
  }

  btnAttachRef.hidden = !canContext;
  btnSendSelection.hidden = !(canContext && cachedSelectionText.length > 0);
  if (cachedSelectionText.length > 0) {
    btnSendSelection.textContent = `${t().sendSelection} (${cachedSelectionText.length})`;
  } else {
    btnSendSelection.textContent = t().sendSelection;
  }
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
  docTitleEl.textContent = doc.displayName || doc.fileName;
  docTitleEl.title = doc.path;
  docMetaEl.textContent = formatBytes(doc.sizeBytes);
  refreshContextButtons();
}

async function openLauncher(): Promise<void> {
  const seq = ++loadSequence;
  clearActiveViewer();
  setHeaderForLauncher();
  showLoading(t().loadingRecent);

  try {
    const data = await client.getRecentDocuments();
    if (seq !== loadSequence) return;
    lastPayload = {
      mode: 'launcher',
      recent: data.recent,
      allowedRoots: data.allowedRoots,
    };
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
  showLoading(t().openingPath(targetPath));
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
  lastPayload = payload;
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
      showLoading(t().renderingWord(doc.fileName));
      const prep = await client.prepareDocx(doc.path);
      if (seq !== loadSequence) return;

      if (prep.renderMode === 'pdf') {
        const loader = showLoading(t().loadingFile(doc.fileName), true);
        const { bytes } = await client.readDocxCachedPdf(doc.path, (loaded, total) => {
          if (seq === loadSequence) {
            loader.setProgress(loaded, total);
          }
        });
        if (seq !== loadSequence) return;

        showLoading(t().renderingWord(doc.fileName));
        activeViewer = await mountPdfViewer(
          stageEl,
          controlsEl,
          doc,
          bytes,
          refreshContextButtons,
          {
            label: 'DOCX',
            unitLabel: t().page,
          },
        );
        refreshContextButtons();
        return;
      }

      const loader = showLoading(t().loadingFile(doc.fileName), true);
      const { bytes } = await client.readBinaryDocument(doc.path, (loaded, total) => {
        if (seq === loadSequence) {
          loader.setProgress(loaded, total);
        }
      });
      if (seq !== loadSequence) return;

      showLoading(t().renderingWord(doc.fileName));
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
      showLoading(t().preparingDeck(doc.fileName));
      const prep = await client.preparePptx(doc.path);
      if (seq !== loadSequence) return;

      if (prep.renderMode === 'pdf') {
        const loader = showLoading(t().loadingSlidesHiFi, true);
        const { bytes } = await client.readPptxCachedPdf(doc.path, (loaded, total) => {
          if (seq === loadSequence) {
            loader.setProgress(loaded, total);
          }
        });
        if (seq !== loadSequence) return;

        showLoading(t().renderingSlides(doc.fileName));
        activeViewer = await mountPdfViewer(
          stageEl,
          controlsEl,
          doc,
          bytes,
          refreshContextButtons,
          {
            label: 'PPTX',
            unitLabel: t().slide,
            notesByPage: prep.notesBySlide,
          },
        );
        refreshContextButtons();
        return;
      }

      const loader = showLoading(t().loadingFile(doc.fileName), true);
      const { bytes } = await client.readBinaryDocument(doc.path, (loaded, total) => {
        if (seq === loadSequence) {
          loader.setProgress(loaded, total);
        }
      });
      if (seq !== loadSequence) return;

      showLoading(t().renderingSlides(doc.fileName));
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

    const loader = showLoading(t().loadingFile(doc.fileName), true);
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
      showLoading(t().renderingPdf(doc.fileName));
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

// Prevent mousedown on context buttons from stealing focus & clearing window.getSelection()!
btnSendSelection.addEventListener('mousedown', (event) => {
  event.preventDefault();
});

btnSendSelection.addEventListener('click', async () => {
  if (!activeViewer || !currentDocument) return;
  const selected = activeViewer.getSelectedText() || cachedSelectionText;
  if (!selected) return;

  const ref = activeViewer.getReferenceContext();
  const payload = `${ref}\n\n${t().excerptLabel}\n"""\n${selected}\n"""`;

  try {
    await client.attachContext(payload);
    contextAttached = true;
    refreshContextButtons();
    showToast(t().selectionAttached(selected.length));
  } catch (error) {
    showToast(error instanceof Error ? error.message : t().attachFailed, true);
  }
});

btnAttachRef.addEventListener('click', async () => {
  if (!activeViewer || !currentDocument) return;
  const ref = activeViewer.getReferenceContext();

  try {
    await client.attachContext(ref);
    contextAttached = true;
    refreshContextButtons();
    showToast(t().refAttached);
  } catch (error) {
    showToast(error instanceof Error ? error.message : t().attachFailed, true);
  }
});

btnClearContext.addEventListener('click', async () => {
  try {
    await client.clearContext();
    contextAttached = false;
    refreshContextButtons();
    showToast(t().contextCleared);
  } catch (error) {
    showToast(error instanceof Error ? error.message : t().clearFailed, true);
  }
});

btnLang.addEventListener('click', async () => {
  const next: UiLanguage = getLanguage() === 'es' ? 'en' : 'es';
  setLanguage(next);
  applyToolbarLabels();
  void client.setLanguagePreference(next);
  if (lastPayload) {
    await renderPayload(lastPayload);
  }
});

document.addEventListener('selectionchange', () => refreshContextButtons());
stageEl.addEventListener('mouseup', () => refreshContextButtons());
stageEl.addEventListener('keyup', () => refreshContextButtons());

// Register MCP App handlers BEFORE connect() so no initial notification is missed.
app.ontoolinput = ({ arguments: args }) => {
  const pathArg = typeof args?.path === 'string' ? args.path : '';
  showLoading(pathArg ? t().openingPath(pathArg) : t().connecting);
};

app.ontoolresult = (result) => {
  if (result.isError) {
    const text = result.content?.find((item) => item.type === 'text' && 'text' in item)?.text;
    showError(text ?? t().toolErrorFallback);
    return;
  }

  if (result.structuredContent) {
    void renderPayload(result.structuredContent as unknown as ViewerToolPayload);
  } else {
    void openLauncher();
  }
};

app.ontoolcancelled = () => {
  showError(t().cancelled);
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
  setLanguage('es');
  applyToolbarLabels();

  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) {
    applyDocumentTheme(ctx.theme);
  }
  if (ctx?.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }

  const prefs = await client.getPreferences();
  if (prefs.language !== getLanguage()) {
    setLanguage(prefs.language);
    applyToolbarLabels();
    if (lastPayload) {
      await renderPayload(lastPayload);
    }
  } else {
    refreshContextButtons();
  }
}

void bootstrap();
