export interface OutlineItem {
  id: string;
  level: number;
  text: string;
  paragraphIndex: number;
}

export interface DocComment {
  id: string;
  author: string;
  date?: string;
  text: string;
}

export interface DocRevision {
  id: string;
  type: 'insert' | 'delete';
  author: string;
  date?: string;
  text: string;
}

export interface DocStats {
  paragraphs: number;
  words: number;
  characters: number;
  tables: number;
  images: number;
  pagesReported?: number;
}

export interface DocProperties {
  title?: string;
  creator?: string;
  lastModifiedBy?: string;
  created?: string;
  modified?: string;
  subject?: string;
  description?: string;
}

export interface DocSummary {
  filePath: string;
  fileName: string;
  sizeBytes: number;
  mtimeMs: number;
  fingerprint: string;
  properties: DocProperties;
  stats: DocStats;
  outline: OutlineItem[];
  comments: DocComment[];
  revisions: DocRevision[];
  previewText: string;
}

export interface RecentFileEntry {
  filePath: string;
  fileName: string;
  lastOpenedAt: string;
  sizeBytes?: number;
}

export interface BrowseEntry {
  name: string;
  path: string;
  isDirectory: boolean;
  isDocx: boolean;
  sizeBytes?: number;
  mtimeMs?: number;
}

export interface QuickShortcut {
  label: string;
  path: string;
}

export interface BrowseResult {
  currentPath: string;
  parentPath: string | null;
  shortcuts: QuickShortcut[];
  entries: BrowseEntry[];
}

export interface ViewerPreferences {
  viewMode: 'page' | 'reflow';
  zoom: number;
  liveWatch: boolean;
  showSidePanel: boolean;
}

export interface PersistedState {
  recentFiles: RecentFileEntry[];
  preferences: ViewerPreferences;
}
