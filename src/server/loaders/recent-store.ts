import fs from 'node:fs/promises';
import path from 'node:path';
import { MAX_RECENT_DOCUMENTS } from '../../shared/constants.js';
import type { DocumentMeta, RecentDocumentEntry } from '../../shared/types.js';
import { isGeneratedMediaFilename, resolveDocumentDisplayName } from './title-resolver.js';

function normalizePathKey(targetPath: string): string {
  const resolved = path.resolve(targetPath);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

async function fileExists(targetPath: string): Promise<boolean> {
  try {
    await fs.access(targetPath);
    return true;
  } catch {
    return false;
  }
}

export class RecentStore {
  private readonly filePath: string | null;
  private memoryEntries: RecentDocumentEntry[] = [];

  constructor(dataDir?: string) {
    this.filePath = dataDir ? path.join(dataDir, 'recent.json') : null;
  }

  private async persist(entries: RecentDocumentEntry[]): Promise<void> {
    this.memoryEntries = entries;
    if (!this.filePath) return;
    try {
      await fs.mkdir(path.dirname(this.filePath), { recursive: true });
      await fs.writeFile(this.filePath, JSON.stringify(entries, null, 2), 'utf8');
    } catch {
      // Persistence errors should not block viewing documents.
    }
  }

  private async loadRaw(): Promise<RecentDocumentEntry[]> {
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

  /**
   * Lists recent documents, automatically pruning entries whose files no longer
   * exist on disk and enriching legacy generated `media_*` entries with titles.
   */
  async list(): Promise<RecentDocumentEntry[]> {
    const rawEntries = await this.loadRaw();
    const alive: RecentDocumentEntry[] = [];
    let dirty = false;

    for (const entry of rawEntries) {
      if (!(await fileExists(entry.path))) {
        dirty = true;
        continue;
      }

      if (!entry.displayName && isGeneratedMediaFilename(entry.fileName)) {
        const resolvedTitle = await resolveDocumentDisplayName({
          path: entry.path,
          fileName: entry.fileName,
          kind: entry.kind,
          extension: path.extname(entry.fileName).toLowerCase(),
        });
        if (resolvedTitle !== entry.fileName) {
          alive.push({ ...entry, displayName: resolvedTitle });
          dirty = true;
          continue;
        }
      }

      alive.push(entry);
    }

    if (dirty) {
      await this.persist(alive);
    }

    return [...alive];
  }

  async record(doc: DocumentMeta): Promise<RecentDocumentEntry[]> {
    const current = await this.list();
    const normalizedPath = normalizePathKey(doc.path);

    const filtered = current.filter(
      (entry) => normalizePathKey(entry.path) !== normalizedPath,
    );

    const nextEntry: RecentDocumentEntry = {
      path: doc.path,
      fileName: doc.fileName,
      displayName: doc.displayName ?? doc.fileName,
      kind: doc.kind,
      sizeBytes: doc.sizeBytes,
      openedAt: new Date().toISOString(),
    };

    const updated = [nextEntry, ...filtered].slice(0, MAX_RECENT_DOCUMENTS);
    await this.persist(updated);
    return updated;
  }

  async remove(targetPath: string): Promise<RecentDocumentEntry[]> {
    const current = await this.loadRaw();
    const normalizedTarget = normalizePathKey(targetPath);
    const updated = current.filter(
      (entry) => normalizePathKey(entry.path) !== normalizedTarget,
    );
    if (updated.length !== current.length) {
      await this.persist(updated);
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
    (obj.displayName === undefined || typeof obj.displayName === 'string') &&
    (obj.kind === 'pdf' ||
      obj.kind === 'docx' ||
      obj.kind === 'pptx' ||
      obj.kind === 'image') &&
    typeof obj.sizeBytes === 'number' &&
    typeof obj.openedAt === 'string'
  );
}
