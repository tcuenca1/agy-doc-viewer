import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  BLOCKED_FILE_PATTERNS,
  BLOCKED_PATH_SEGMENTS,
  DEFAULT_MAX_FILE_BYTES,
  SUPPORTED_EXTENSIONS,
} from '../../shared/constants.js';
import type { DocumentMeta } from '../../shared/types.js';

export type DocumentErrorCode =
  | 'INVALID_PATH'
  | 'NOT_FOUND'
  | 'NOT_A_FILE'
  | 'OUTSIDE_ALLOWED_ROOTS'
  | 'SENSITIVE_PATH'
  | 'UNSUPPORTED_EXTENSION'
  | 'FILE_TOO_LARGE';

export class DocumentAccessError extends Error {
  readonly code: DocumentErrorCode;

  constructor(code: DocumentErrorCode, message: string) {
    super(message);
    this.name = 'DocumentAccessError';
    this.code = code;
  }
}

export interface PathValidatorOptions {
  allowedRoots?: string[];
  maxFileBytes?: number;
}

function normalizeForComparison(targetPath: string): string {
  const resolved = path.resolve(targetPath);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function safeRealpath(targetPath: string): string {
  try {
    return fs.realpathSync(targetPath);
  } catch {
    return path.resolve(targetPath);
  }
}

export function resolveAllowedRoots(customRoots?: string[]): string[] {
  const roots =
    customRoots && customRoots.length > 0 ? customRoots : [os.homedir()];

  return roots
    .map((root) => root.trim())
    .filter(Boolean)
    .map((root) => safeRealpath(expandHome(root)));
}

export function expandHome(inputPath: string): string {
  const trimmed = inputPath.trim();
  if (trimmed === '~') {
    return os.homedir();
  }
  if (trimmed.startsWith('~/') || trimmed.startsWith('~\\')) {
    return path.join(os.homedir(), trimmed.slice(2));
  }
  return trimmed;
}

function isInsideRoot(candidatePath: string, rootPath: string): boolean {
  const normalizedCandidate = normalizeForComparison(candidatePath);
  const normalizedRoot = normalizeForComparison(rootPath);
  if (normalizedCandidate === normalizedRoot) {
    return true;
  }
  const rootWithSep = normalizedRoot.endsWith(path.sep)
    ? normalizedRoot
    : `${normalizedRoot}${path.sep}`;
  return normalizedCandidate.startsWith(rootWithSep);
}

function hasSensitiveSegment(resolvedPath: string): boolean {
  const normalized = resolvedPath.replace(/\\/g, '/').toLowerCase();
  const segments = normalized.split('/').filter(Boolean);

  for (const segment of segments) {
    if (BLOCKED_PATH_SEGMENTS.has(segment)) {
      return true;
    }
  }

  for (const blocked of BLOCKED_PATH_SEGMENTS) {
    if (blocked.includes('/') && normalized.includes(`/${blocked}/`)) {
      return true;
    }
  }

  const baseName = path.basename(resolvedPath);
  return BLOCKED_FILE_PATTERNS.some((pattern) => pattern.test(baseName));
}

export class PathValidator {
  readonly allowedRoots: string[];
  readonly maxFileBytes: number;

  constructor(options: PathValidatorOptions = {}) {
    this.allowedRoots = resolveAllowedRoots(options.allowedRoots);
    this.maxFileBytes = options.maxFileBytes ?? DEFAULT_MAX_FILE_BYTES;
  }

  validate(rawPath: string, initialPage?: number): DocumentMeta {
    if (!rawPath || typeof rawPath !== 'string' || !rawPath.trim()) {
      throw new DocumentAccessError('INVALID_PATH', 'A non-empty local file path is required.');
    }

    if (rawPath.includes('\0')) {
      throw new DocumentAccessError('INVALID_PATH', 'Path contains invalid null bytes.');
    }

    const expanded = expandHome(rawPath);
    const candidate = path.resolve(expanded);

    if (!fs.existsSync(candidate)) {
      throw new DocumentAccessError('NOT_FOUND', `File not found: ${candidate}`);
    }

    let realPath: string;
    try {
      realPath = fs.realpathSync(candidate);
    } catch {
      throw new DocumentAccessError('NOT_FOUND', `Unable to resolve file path: ${candidate}`);
    }

    const isAllowed = this.allowedRoots.some((root) => isInsideRoot(realPath, root));
    if (!isAllowed) {
      throw new DocumentAccessError(
        'OUTSIDE_ALLOWED_ROOTS',
        `Access denied: "${realPath}" is outside allowed directories (${this.allowedRoots.join(', ')}).`,
      );
    }

    if (hasSensitiveSegment(realPath)) {
      throw new DocumentAccessError(
        'SENSITIVE_PATH',
        `Access denied: "${path.basename(realPath)}" is in a protected or sensitive location.`,
      );
    }

    const stat = fs.statSync(realPath);
    if (!stat.isFile()) {
      throw new DocumentAccessError('NOT_A_FILE', `Path is not a regular file: ${realPath}`);
    }

    const extension = path.extname(realPath).toLowerCase();
    const descriptor = SUPPORTED_EXTENSIONS[extension];
    if (!descriptor) {
      const supported = Object.keys(SUPPORTED_EXTENSIONS).join(', ');
      throw new DocumentAccessError(
        'UNSUPPORTED_EXTENSION',
        `Unsupported file type "${extension || '(none)'}". Supported extensions: ${supported}.`,
      );
    }

    if (stat.size > this.maxFileBytes) {
      const maxMb = (this.maxFileBytes / (1024 * 1024)).toFixed(1);
      const actualMb = (stat.size / (1024 * 1024)).toFixed(1);
      throw new DocumentAccessError(
        'FILE_TOO_LARGE',
        `File size (${actualMb} MiB) exceeds the configured maximum of ${maxMb} MiB.`,
      );
    }

    const meta: DocumentMeta = {
      path: realPath,
      fileName: path.basename(realPath),
      extension,
      kind: descriptor.kind,
      mimeType: descriptor.mimeType,
      sizeBytes: stat.size,
      modifiedAt: stat.mtime.toISOString(),
    };

    if (typeof initialPage === 'number' && Number.isInteger(initialPage) && initialPage >= 1) {
      meta.initialPage = initialPage;
    }

    return meta;
  }
}
