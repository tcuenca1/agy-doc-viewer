import type { DocumentKind } from './types.js';

export const APP_NAME = 'Agy Doc Viewer';
export const APP_VERSION = '0.2.0';
export const APP_RESOURCE_URI = 'ui://agy-doc-viewer/app.html';
export const APP_RESOURCE_MIME = 'text/html;profile=mcp-app';

/**
 * 480 KiB raw binary ~= 640 KiB Base64, leaving ample headroom below
 * Antigravity's 1 MiB CallToolResult payload limit.
 */
export const DEFAULT_CHUNK_BYTES = 480 * 1024;

/** Maximum allowed local file size (50 MiB by default). */
export const DEFAULT_MAX_FILE_BYTES = 50 * 1024 * 1024;

/** Maximum serialized HTML size returned for a DOCX document (750 KiB). */
export const MAX_DOCX_HTML_BYTES = 750 * 1024;

/** Maximum number of recent documents remembered in PLUGIN_DATA. */
export const MAX_RECENT_DOCUMENTS = 15;

export interface ExtensionDescriptor {
  kind: DocumentKind;
  mimeType: string;
}

export const SUPPORTED_EXTENSIONS: Record<string, ExtensionDescriptor> = {
  '.pdf': { kind: 'pdf', mimeType: 'application/pdf' },
  '.docx': {
    kind: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  '.pptx': {
    kind: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  '.jpg': { kind: 'image', mimeType: 'image/jpeg' },
  '.jpeg': { kind: 'image', mimeType: 'image/jpeg' },
  '.png': { kind: 'image', mimeType: 'image/png' },
  '.webp': { kind: 'image', mimeType: 'image/webp' },
  '.svg': { kind: 'image', mimeType: 'image/svg+xml' },
};

export const BLOCKED_PATH_SEGMENTS = new Set([
  '.ssh',
  '.aws',
  '.gnupg',
  '.gpg',
  '.kube',
  '.docker',
  '.config/gcloud',
  'keychain',
  'keyrings',
]);

export const BLOCKED_FILE_PATTERNS: RegExp[] = [
  /^\.env(\..+)?$/i,
  /^id_(rsa|dsa|ecdsa|ed25519)(\.pub)?$/i,
  /^\.npmrc$/i,
  /^\.netrc$/i,
  /^\.git-credentials$/i,
];
