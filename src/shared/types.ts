export type DocumentKind = 'pdf' | 'docx' | 'pptx' | 'image';

export interface DocumentMeta {
  path: string;
  fileName: string;
  displayName?: string;
  extension: string;
  kind: DocumentKind;
  mimeType: string;
  sizeBytes: number;
  modifiedAt: string;
  initialPage?: number;
}

export interface RecentDocumentEntry {
  path: string;
  fileName: string;
  displayName?: string;
  kind: DocumentKind;
  sizeBytes: number;
  openedAt: string;
}

export interface OpenDocumentSuccessPayload {
  [key: string]: unknown;
  mode: 'document';
  document: DocumentMeta;
  recent: RecentDocumentEntry[];
}

export interface OpenLauncherPayload {
  [key: string]: unknown;
  mode: 'launcher';
  recent: RecentDocumentEntry[];
  allowedRoots: string[];
  message?: string;
}

export type ViewerToolPayload = OpenDocumentSuccessPayload | OpenLauncherPayload;

export interface ChunkResponse {
  [key: string]: unknown;
  path: string;
  mimeType: string;
  offset: number;
  length: number;
  totalBytes: number;
  chunkBase64: string;
  hasMore: boolean;
  nextOffset: number;
}

export interface DocxHeading {
  id: string;
  level: number;
  text: string;
}

export interface DocxResponse {
  [key: string]: unknown;
  path: string;
  fileName: string;
  html: string;
  headings: DocxHeading[];
  warnings: string[];
  truncated: boolean;
}

export interface PptxPrepareResponse {
  [key: string]: unknown;
  path: string;
  fileName: string;
  renderMode: 'pdf' | 'native';
  notesBySlide: Record<string, string>;
}

export interface DocxPrepareResponse {
  [key: string]: unknown;
  path: string;
  fileName: string;
  renderMode: 'pdf' | 'native';
}

export type UiLanguage = 'es' | 'en';

export interface UiPreferences {
  [key: string]: unknown;
  language: UiLanguage;
}

export interface RecentDocumentsResponse {
  [key: string]: unknown;
  recent: RecentDocumentEntry[];
  allowedRoots: string[];
}
