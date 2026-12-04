import type { UiLanguage } from '../shared/types.js';

export interface UiStrings {
  connecting: string;
  homeTitle: string;
  sendSelection: string;
  sendSelectionTitle: string;
  attachRef: string;
  attachRefTitle: string;
  clearContextTitle: string;
  langToggleTitle: string;
  errorTitle: string;
  backToLauncher: string;
  toolErrorFallback: string;
  cancelled: string;
  loadingRecent: string;
  openingPath: (path: string) => string;
  loadingFile: (name: string) => string;
  renderingWord: (name: string) => string;
  preparingDeck: (name: string) => string;
  loadingSlidesHiFi: string;
  renderingSlides: (name: string) => string;
  renderingPdf: (name: string) => string;
  selectionAttached: (chars: number) => string;
  refAttached: string;
  contextCleared: string;
  attachFailed: string;
  clearFailed: string;
  excerptLabel: string;
  // Launcher
  launcherHeading: string;
  launcherDesc: string;
  launcherPlaceholder: string;
  launcherInputLabel: string;
  launcherOpenBtn: string;
  recentHeading: string;
  noRecent: string;
  attachedFile: string;
  allowedRootsLabel: (roots: string) => string;
  // Controls
  zoomOut: string;
  zoomIn: string;
  fit: string;
  fitWidth: string;
  fitViewport: string;
  actualSize: string;
  prev: string;
  next: string;
  page: string;
  slide: string;
  ofWord: string;
  notes: string;
  notesTitle: string;
  speakerNotesHeading: (unit: string, num: number) => string;
  // DOCX
  modePage: string;
  modePageTitle: string;
  modeReader: string;
  modeReaderTitle: string;
  outline: string;
  outlineTitle: string;
  sections: string;
  fontDown: string;
  fontUp: string;
  loadingReader: string;
  emptyDocx: string;
  topOfDoc: string;
  pageBreakMarker: (pageNum: number) => string;
  // PPTX
  emptyPptx: string;
  // Context refs
  refImage: (name: string, dims: string, path: string, zoomPct: number) => string;
  refPdf: (label: string, name: string, unit: string, cur: number, total: number, path: string) => string;
  refDocxSection: (name: string, section: string, path: string) => string;
  refDocxPage: (name: string, cur: number, total: number, path: string) => string;
  refPptx: (name: string, cur: number, total: number, path: string) => string;
}

const ES: UiStrings = {
  connecting: 'Conectando con Antigravity…',
  homeTitle: 'Documentos recientes y abrir archivo',
  sendSelection: 'Enviar selección',
  sendSelectionTitle: 'Adjuntar el texto seleccionado a tu próximo mensaje del chat',
  attachRef: 'Adjuntar ref.',
  attachRefTitle: 'Adjuntar la referencia de página, diapositiva o sección actual al próximo mensaje',
  clearContextTitle: 'Quitar contexto adjunto del visor',
  langToggleTitle: 'Cambiar idioma de la interfaz (ES / EN)',
  errorTitle: 'No se pudo mostrar el documento',
  backToLauncher: '← Volver a documentos recientes',
  toolErrorFallback: 'La herramienta devolvió un error.',
  cancelled: 'La carga del documento fue cancelada.',
  loadingRecent: 'Cargando documentos recientes…',
  openingPath: (p) => `Abriendo ${p}…`,
  loadingFile: (n) => `Cargando "${n}"…`,
  renderingWord: (n) => `Renderizando hojas de "${n}"…`,
  preparingDeck: (n) => `Preparando presentación "${n}"…`,
  loadingSlidesHiFi: 'Cargando diapositivas en alta fidelidad…',
  renderingSlides: (n) => `Renderizando diapositivas de "${n}"…`,
  renderingPdf: (n) => `Renderizando PDF "${n}"…`,
  selectionAttached: (chars) => `Selección adjuntada (${chars} caracteres) a tu próximo mensaje`,
  refAttached: 'Referencia del documento adjuntada a tu próximo mensaje',
  contextCleared: 'Contexto adjunto eliminado',
  attachFailed: 'No se pudo adjuntar el contexto',
  clearFailed: 'No se pudo quitar el contexto',
  excerptLabel: 'Fragmento seleccionado:',
  launcherHeading: 'Abrir un documento local',
  launcherDesc:
    'Ingresa una ruta local o elige un archivo reciente. También puedes pedirle al agente que abra cualquier PDF, DOCX, PPTX o imagen directamente.',
  launcherPlaceholder: '~/Documentos/arquitectura.pdf',
  launcherInputLabel: 'Ruta de documento local',
  launcherOpenBtn: 'Abrir',
  recentHeading: 'Documentos recientes',
  noRecent: 'Aún no hay documentos recientes.',
  attachedFile: 'Archivo adjunto',
  allowedRootsLabel: (r) => `Rutas permitidas: ${r}`,
  zoomOut: 'Alejar',
  zoomIn: 'Acercar',
  fit: 'Ajustar',
  fitWidth: 'Ajustar al ancho',
  fitViewport: 'Ajustar a pantalla',
  actualSize: 'Tamaño real (100%)',
  prev: 'Anterior',
  next: 'Siguiente',
  page: 'Página',
  slide: 'Diapositiva',
  ofWord: 'de',
  notes: 'Notas',
  notesTitle: 'Mostrar u ocultar notas del orador',
  speakerNotesHeading: (u, n) => `Notas del orador — ${u} ${n}`,
  modePage: 'Página',
  modePageTitle: 'Vista de hojas tipo Word (márgenes, interlineado y dimensiones)',
  modeReader: 'Lectura',
  modeReaderTitle: 'Modo lectura adaptado al tema con índice de secciones',
  outline: 'Índice',
  outlineTitle: 'Mostrar u ocultar índice',
  sections: 'Secciones',
  fontDown: 'Reducir tamaño de fuente',
  fontUp: 'Aumentar tamaño de fuente',
  loadingReader: 'Cargando modo lectura adaptado al tema…',
  emptyDocx: 'Este documento DOCX parece estar vacío.',
  topOfDoc: 'Inicio del documento',
  pageBreakMarker: (n) => `Página ${n}`,
  emptyPptx: 'No se encontraron diapositivas en esta presentación.',
  refImage: (name, dims, p, z) =>
    `Referencia de imagen: "${name}"${dims}\nRuta: ${p}\nZoom actual: ${z}%`,
  refPdf: (label, name, unit, cur, total, p) =>
    `Referencia ${label}: "${name}" — ${unit} ${cur} de ${total}\nRuta: ${p}`,
  refDocxSection: (name, sec, p) =>
    `Referencia DOCX: "${name}" — Sección: "${sec}"\nRuta: ${p}`,
  refDocxPage: (name, cur, total, p) =>
    `Referencia DOCX: "${name}" — Página ${cur} de ${total}\nRuta: ${p}`,
  refPptx: (name, cur, total, p) =>
    `Referencia PPTX: "${name}" — Diapositiva ${cur} de ${total}\nRuta: ${p}`,
};

const EN: UiStrings = {
  connecting: 'Connecting to Antigravity…',
  homeTitle: 'Recent documents & open file',
  sendSelection: 'Send selection',
  sendSelectionTitle: 'Attach highlighted text to your next chat message',
  attachRef: 'Attach ref',
  attachRefTitle: 'Attach current page, slide, or section reference to your next chat message',
  clearContextTitle: 'Clear attached viewer context',
  langToggleTitle: 'Switch UI language (ES / EN)',
  errorTitle: 'Unable to display document',
  backToLauncher: '← Back to recent documents',
  toolErrorFallback: 'The tool returned an error.',
  cancelled: 'Document loading was cancelled.',
  loadingRecent: 'Loading recent documents…',
  openingPath: (p) => `Opening ${p}…`,
  loadingFile: (n) => `Loading "${n}"…`,
  renderingWord: (n) => `Rendering Word pages for "${n}"…`,
  preparingDeck: (n) => `Preparing presentation "${n}"…`,
  loadingSlidesHiFi: 'Loading high-fidelity slides…',
  renderingSlides: (n) => `Rendering slides for "${n}"…`,
  renderingPdf: (n) => `Rendering PDF "${n}"…`,
  selectionAttached: (chars) => `Selection attached (${chars} chars) to your next message`,
  refAttached: 'Document reference attached to your next message',
  contextCleared: 'Cleared attached viewer context',
  attachFailed: 'Failed to attach context',
  clearFailed: 'Failed to clear context',
  excerptLabel: 'Selected excerpt:',
  launcherHeading: 'Open a local document',
  launcherDesc:
    'Enter a local file path or choose a recently viewed file. You can also ask the agent to open any PDF, DOCX, PPTX, or image directly.',
  launcherPlaceholder: '~/Documents/architecture.pdf',
  launcherInputLabel: 'Local document path',
  launcherOpenBtn: 'Open',
  recentHeading: 'Recent documents',
  noRecent: 'No recent documents yet.',
  attachedFile: 'Attached file',
  allowedRootsLabel: (r) => `Allowed roots: ${r}`,
  zoomOut: 'Zoom out',
  zoomIn: 'Zoom in',
  fit: 'Fit',
  fitWidth: 'Fit width',
  fitViewport: 'Fit to viewport',
  actualSize: 'Actual size (100%)',
  prev: 'Previous',
  next: 'Next',
  page: 'Page',
  slide: 'Slide',
  ofWord: 'of',
  notes: 'Notes',
  notesTitle: 'Toggle speaker notes',
  speakerNotesHeading: (u, n) => `Speaker notes — ${u} ${n}`,
  modePage: 'Page',
  modePageTitle: 'Word-like page layout (margins, line spacing, dimensions)',
  modeReader: 'Reader',
  modeReaderTitle: 'Theme-adapted reading mode with section outline',
  outline: 'Outline',
  outlineTitle: 'Toggle table of contents',
  sections: 'Sections',
  fontDown: 'Decrease font size',
  fontUp: 'Increase font size',
  loadingReader: 'Loading theme-adapted reader view…',
  emptyDocx: 'This DOCX document appears to be empty.',
  topOfDoc: 'Top of document',
  pageBreakMarker: (n) => `Page ${n}`,
  emptyPptx: 'No slides found in this presentation.',
  refImage: (name, dims, p, z) =>
    `Image reference: "${name}"${dims}\nPath: ${p}\nCurrent zoom: ${z}%`,
  refPdf: (label, name, unit, cur, total, p) =>
    `${label} reference: "${name}" — ${unit} ${cur} of ${total}\nPath: ${p}`,
  refDocxSection: (name, sec, p) =>
    `DOCX reference: "${name}" — Section: "${sec}"\nPath: ${p}`,
  refDocxPage: (name, cur, total, p) =>
    `DOCX reference: "${name}" — Page ${cur} of ${total}\nPath: ${p}`,
  refPptx: (name, cur, total, p) =>
    `PPTX reference: "${name}" — Slide ${cur} of ${total}\nPath: ${p}`,
};

let currentLanguage: UiLanguage = 'es';

export function getLanguage(): UiLanguage {
  return currentLanguage;
}

export function setLanguage(lang: UiLanguage): void {
  currentLanguage = lang;
  document.documentElement.lang = lang;
}

export function t(): UiStrings {
  return currentLanguage === 'en' ? EN : ES;
}
