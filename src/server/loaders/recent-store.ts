import fs from 'node:fs/promises';
import path from 'node:path';
import { MAX_RECENT_DOCUMENTS } from '../../shared/constants.js';
import type { DocumentMeta, RecentDocumentEntry } from '../../shared/types.js';

export class RecentStore {
  private readonly filePath: string | null;
  private memoryEntries: RecentDocumentEntry[] = [];

  constructor(dataDir?: string) {
    this.filePath = dataDir ? path.join(dataDir, 'recent.json') : null;
  }

  async list(): Promise<RecentDocumentEntry[]> {
    if (!this.filePath) {
      return [...this.memoryEntries];
    }

    try {
      const raw = await fs.readFile(this.filePath, 'utf8');
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) {
        this.memoryEntries = parsed.filter(isRecentEntry).slice(0, MAX_RECENT_DOCUMENTS);
      }
    } catch {
      // Missing or unreadable file is treated as an empty recent list.
    }

    return [...this.memoryEntries];
  }

  async record(doc: DocumentMeta): Promise<RecentDocumentEntry[]> {
    const current = await this.list();
    const normalizedPath =
      process.platform === 'win32' ? doc.path.toLowerCase() : doc.path;

    const filtered = current.filter((entry) => {
      const existing =
        process.platform === 'win32' ? entry.path.toLowerCase() : entry.path;
      return existing !== normalizedPath;
    });

    const nextEntry: RecentDocumentEntry = {
      path: doc.path,
      fileName: doc.fileName,
      kind: doc.kind,
      sizeBytes: doc.sizeBytes,
      openedAt: new Date().toISOString(),
    };

    const updated = [nextEntry, ...filtered].slice(0, MAX_RECENT_DOCUMENTS);
    this.memoryEntries = updated;

    if (this.filePath) {
      try {
        await fs.mkdir(path.dirname(this.filePath), { recursive: true });
        await fs.writeFile(this.filePath, JSON.stringify(updated, null, 2), 'utf8');
      } catch {
        // Persistence errors should not block viewing documents.
      }
    }

    return updated;
  }
}

function isRecentEntry(value: unknown): value is RecentDocumentEntry {
  if (!value || typeof value !== 'object') {
    return false;
  }
  const obj = value as Record<string, unknown>;
  return (
    typeof obj.path === 'string' &&
    typeof obj.fileName === 'string' &&
    (obj.kind === 'pdf' ||
      obj.kind === 'docx' ||
      obj.kind === 'pptx' ||
      obj.kind === 'image') &&
    typeof obj.sizeBytes === 'number' &&
    typeof obj.openedAt === 'string'
  );
}
