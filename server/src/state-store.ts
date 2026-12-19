import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { PersistedState, RecentFileEntry, ViewerPreferences } from './types.js';

const DEFAULT_PREFERENCES: ViewerPreferences = {
  viewMode: 'page',
  zoom: 100,
  liveWatch: true,
  showSidePanel: true,
};

const MAX_RECENT = 20;

export class StateStore {
  private readonly statePath: string;
  private state: PersistedState = {
    recentFiles: [],
    preferences: { ...DEFAULT_PREFERENCES },
  };
  private loaded = false;

  constructor(dataDir?: string) {
    const dir = dataDir || path.join(os.homedir(), '.gemini', 'word-viewer-data');
    this.statePath = path.join(dir, 'state.json');
  }

  async load(): Promise<PersistedState> {
    if (this.loaded) return this.state;
    try {
      const raw = await fs.readFile(this.statePath, 'utf-8');
      const parsed = JSON.parse(raw) as Partial<PersistedState>;
      this.state = {
        recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles.slice(0, MAX_RECENT) : [],
        preferences: {
          ...DEFAULT_PREFERENCES,
          ...(parsed.preferences ?? {}),
        },
      };
    } catch {
      this.state = {
        recentFiles: [],
        preferences: { ...DEFAULT_PREFERENCES },
      };
    }
    this.loaded = true;
    return this.state;
  }

  private async save(): Promise<void> {
    const dir = path.dirname(this.statePath);
    await fs.mkdir(dir, { recursive: true });
    const tmpPath = `${this.statePath}.tmp-${process.pid}-${Date.now()}`;
    await fs.writeFile(tmpPath, JSON.stringify(this.state, null, 2), 'utf-8');
    await fs.rename(tmpPath, this.statePath);
  }

  async recordRecentFile(filePath: string, sizeBytes?: number): Promise<RecentFileEntry[]> {
    await this.load();
    const key = process.platform === 'win32' ? filePath.toLowerCase() : filePath;
    const entry: RecentFileEntry = {
      filePath,
      fileName: path.basename(filePath),
      lastOpenedAt: new Date().toISOString(),
      sizeBytes,
    };
    this.state.recentFiles = [
      entry,
      ...this.state.recentFiles.filter((r) => {
        const rKey = process.platform === 'win32' ? r.filePath.toLowerCase() : r.filePath;
        return rKey !== key;
      }),
    ].slice(0, MAX_RECENT);
    await this.save();
    return this.state.recentFiles;
  }

  async getRecentFiles(): Promise<RecentFileEntry[]> {
    await this.load();
    return this.state.recentFiles;
  }

  async getPreferences(): Promise<ViewerPreferences> {
    await this.load();
    return this.state.preferences;
  }

  async updatePreferences(patch: Partial<ViewerPreferences>): Promise<ViewerPreferences> {
    await this.load();
    this.state.preferences = {
      ...this.state.preferences,
      ...patch,
    };
    await this.save();
    return this.state.preferences;
  }
}
