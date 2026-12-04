import fs from 'node:fs/promises';
import path from 'node:path';
import type { UiLanguage, UiPreferences } from '../../shared/types.js';

const DEFAULT_PREFERENCES: UiPreferences = {
  language: 'es',
};

export class PreferencesStore {
  private readonly filePath: string | null;
  private cached: UiPreferences = { ...DEFAULT_PREFERENCES };

  constructor(dataDir?: string) {
    this.filePath = dataDir ? path.join(dataDir, 'preferences.json') : null;
  }

  async get(): Promise<UiPreferences> {
    if (!this.filePath) {
      return { ...this.cached };
    }
    try {
      const raw = await fs.readFile(this.filePath, 'utf8');
      const parsed = JSON.parse(raw) as Record<string, unknown>;
      if (parsed && (parsed.language === 'es' || parsed.language === 'en')) {
        this.cached = { language: parsed.language };
      }
    } catch {
      // Missing file falls back to Spanish default.
    }
    return { ...this.cached };
  }

  async setLanguage(language: UiLanguage): Promise<UiPreferences> {
    this.cached = { language };
    if (this.filePath) {
      try {
        await fs.mkdir(path.dirname(this.filePath), { recursive: true });
        await fs.writeFile(this.filePath, JSON.stringify(this.cached, null, 2), 'utf8');
      } catch {
        // Non-fatal: keep in-memory preference for this session.
      }
    }
    return { ...this.cached };
  }
}
