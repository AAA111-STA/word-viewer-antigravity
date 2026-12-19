import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import type { BrowseEntry, BrowseResult, QuickShortcut } from './types.js';

const SKIP_DIRS = new Set([
  'node_modules',
  '.git',
  '.svn',
  '.hg',
  'dist',
  'build',
  '.venv',
  'venv',
  '__pycache__',
  '$RECYCLE.BIN',
  'System Volume Information',
  'Recovery',
]);

export function normalizeDocxPath(rawPath: string, baseDir?: string): string {
  let cleaned = rawPath.trim();
  if (
    (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
    (cleaned.startsWith("'") && cleaned.endsWith("'"))
  ) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  if (cleaned.startsWith('file:///')) {
    try {
      cleaned = decodeURIComponent(cleaned.slice('file:///'.length));
      if (process.platform === 'win32' && /^[A-Za-z]:/.test(cleaned)) {
        cleaned = cleaned.replace(/\//g, '\\');
      } else if (process.platform !== 'win32' && !cleaned.startsWith('/')) {
        cleaned = '/' + cleaned;
      }
    } catch {
      // Keep original string if URI decoding fails
    }
  }
  if (cleaned.startsWith('~')) {
    cleaned = path.join(os.homedir(), cleaned.slice(1));
  }
  if (!path.isAbsolute(cleaned)) {
    cleaned = path.resolve(baseDir || process.cwd(), cleaned);
  }
  return path.normalize(cleaned);
}

export function isDocxFilename(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith('.docx') && !name.startsWith('~$');
}

async function withRetry<T>(fn: () => Promise<T>, attempts = 3, delayMs = 120): Promise<T> {
  let lastError: unknown;
  for (let i = 0; i < attempts; i++) {
    try {
      return await fn();
    } catch (err: unknown) {
      lastError = err;
      const code = (err as NodeJS.ErrnoException)?.code;
      if ((code === 'EBUSY' || code === 'EACCES' || code === 'EPERM') && i < attempts - 1) {
        await new Promise((resolve) => setTimeout(resolve, delayMs * (i + 1)));
        continue;
      }
      throw err;
    }
  }
  throw lastError;
}

export async function validateDocxFile(filePath: string): Promise<{
  resolvedPath: string;
  sizeBytes: number;
  mtimeMs: number;
}> {
  const resolvedPath = normalizeDocxPath(filePath);
  if (!resolvedPath.toLowerCase().endsWith('.docx')) {
    throw new Error(`Only .docx files are supported (got: ${path.basename(resolvedPath)})`);
  }
  const stat = await withRetry(() => fs.stat(resolvedPath));
  if (!stat.isFile()) {
    throw new Error(`Path is not a file: ${resolvedPath}`);
  }
  return {
    resolvedPath,
    sizeBytes: stat.size,
    mtimeMs: Math.round(stat.mtimeMs),
  };
}

/**
 * Fast content-aware fingerprint (mtime + size + sha256 of head/tail 64KB).
 * Detects in-place saves by Word/WPS/scripts even on filesystems with coarse mtime resolution.
 */
export async function computeFileFingerprint(filePath: string): Promise<{
  sizeBytes: number;
  mtimeMs: number;
  fingerprint: string;
}> {
  return withRetry(async () => {
    const fh = await fs.open(filePath, 'r');
    try {
      const stat = await fh.stat();
      const sampleSize = 65536;
      const hash = crypto.createHash('sha256');
      if (stat.size <= sampleSize * 2) {
        const buf = Buffer.alloc(stat.size);
        if (stat.size > 0) {
          await fh.read(buf, 0, stat.size, 0);
        }
        hash.update(buf);
      } else {
        const head = Buffer.alloc(sampleSize);
        const tail = Buffer.alloc(sampleSize);
        await fh.read(head, 0, sampleSize, 0);
        await fh.read(tail, 0, sampleSize, stat.size - sampleSize);
        hash.update(head);
        hash.update(tail);
      }
      const digest = hash.digest('hex').slice(0, 16);
      const mtimeMs = Math.round(stat.mtimeMs);
      return {
        sizeBytes: stat.size,
        mtimeMs,
        fingerprint: `${mtimeMs}:${stat.size}:${digest}`,
      };
    } finally {
      await fh.close();
    }
  });
}

export async function readFullDocxBuffer(filePath: string): Promise<Buffer> {
  return withRetry(() => fs.readFile(filePath));
}

export async function readDocxChunk(
  filePath: string,
  offset: number,
  chunkSize = 512 * 1024
): Promise<{
  chunkBase64: string;
  offset: number;
  bytesRead: number;
  totalBytes: number;
  done: boolean;
  fingerprint: string;
}> {
  const safeOffset = Math.max(0, Math.floor(offset));
  const safeChunkSize = Math.min(2 * 1024 * 1024, Math.max(16 * 1024, Math.floor(chunkSize)));

  const fp = await computeFileFingerprint(filePath);
  const { chunkBase64, bytesRead } = await withRetry(async () => {
    const fh = await fs.open(filePath, 'r');
    try {
      const remaining = Math.max(0, fp.sizeBytes - safeOffset);
      const toRead = Math.min(safeChunkSize, remaining);
      if (toRead === 0) {
        return { chunkBase64: '', bytesRead: 0 };
      }
      const buf = Buffer.alloc(toRead);
      const res = await fh.read(buf, 0, toRead, safeOffset);
      return {
        chunkBase64: buf.subarray(0, res.bytesRead).toString('base64'),
        bytesRead: res.bytesRead,
      };
    } finally {
      await fh.close();
    }
  });

  return {
    chunkBase64,
    offset: safeOffset,
    bytesRead,
    totalBytes: fp.sizeBytes,
    done: safeOffset + bytesRead >= fp.sizeBytes,
    fingerprint: fp.fingerprint,
  };
}

export async function getQuickShortcuts(workspaceDirs: string[] = []): Promise<QuickShortcut[]> {
  const shortcuts: QuickShortcut[] = [];
  const seen = new Set<string>();

  const addIfExists = async (label: string, targetPath: string) => {
    const normalized = path.normalize(targetPath);
    const key = process.platform === 'win32' ? normalized.toLowerCase() : normalized;
    if (seen.has(key)) return;
    try {
      const st = await fs.stat(normalized);
      if (st.isDirectory()) {
        seen.add(key);
        shortcuts.push({ label, path: normalized });
      }
    } catch {
      // ignore non-existent dirs
    }
  };

  for (const ws of workspaceDirs) {
    await addIfExists(`Workspace (${path.basename(ws) || ws})`, ws);
  }

  const home = os.homedir();
  await addIfExists('Desktop', path.join(home, 'Desktop'));
  await addIfExists('Documents', path.join(home, 'Documents'));
  await addIfExists('Downloads', path.join(home, 'Downloads'));
  await addIfExists('Home', home);

  if (process.platform === 'win32') {
    shortcuts.push({ label: 'This PC (Drives)', path: '__ROOT__' });
  } else {
    shortcuts.push({ label: 'Root (/)', path: '/' });
  }

  return shortcuts;
}

async function listWindowsDrives(): Promise<BrowseEntry[]> {
  const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');
  const results = await Promise.all(
    letters.map(async (letter): Promise<BrowseEntry | null> => {
      const drivePath = `${letter}:\\`;
      try {
        await fs.access(drivePath);
        return {
          name: `${letter}:\\`,
          path: drivePath,
          isDirectory: true,
          isDocx: false,
        };
      } catch {
        return null;
      }
    })
  );
  return results.filter((item): item is BrowseEntry => item !== null);
}

export async function browseDirectory(
  rawDirPath?: string,
  workspaceDirs: string[] = []
): Promise<BrowseResult> {
  const shortcuts = await getQuickShortcuts(workspaceDirs);
  const trimmed = (rawDirPath ?? '').trim();

  if (
    process.platform === 'win32' &&
    (trimmed === '__ROOT__' || trimmed === '')
  ) {
    if (trimmed === '__ROOT__') {
      const drives = await listWindowsDrives();
      return {
        currentPath: '__ROOT__',
        parentPath: null,
        shortcuts,
        entries: drives,
      };
    }
    // Default empty dir -> first workspace dir or Documents or Home
    const defaultDir = shortcuts[0]?.path || os.homedir();
    return browseDirectory(defaultDir, workspaceDirs);
  }

  const resolved = trimmed
    ? normalizeDocxPath(trimmed)
    : shortcuts[0]?.path || os.homedir();

  const dirEntries = await fs.readdir(resolved, { withFileTypes: true });
  const entries: BrowseEntry[] = [];

  for (const d of dirEntries) {
    if (SKIP_DIRS.has(d.name)) continue;
    if (d.name.startsWith('~$')) continue;

    const fullPath = path.join(resolved, d.name);
    if (d.isDirectory()) {
      entries.push({
        name: d.name,
        path: fullPath,
        isDirectory: true,
        isDocx: false,
      });
    } else if (d.isFile() && isDocxFilename(d.name)) {
      try {
        const st = await fs.stat(fullPath);
        entries.push({
          name: d.name,
          path: fullPath,
          isDirectory: false,
          isDocx: true,
          sizeBytes: st.size,
          mtimeMs: Math.round(st.mtimeMs),
        });
      } catch {
        // skip unreadable files
      }
    }
  }

  entries.sort((a, b) => {
    if (a.isDirectory !== b.isDirectory) return a.isDirectory ? -1 : 1;
    return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
  });

  const parsed = path.parse(resolved);
  let parentPath: string | null = path.dirname(resolved);
  if (parentPath === resolved) {
    parentPath = process.platform === 'win32' ? '__ROOT__' : null;
  }

  return {
    currentPath: resolved,
    parentPath,
    shortcuts,
    entries,
  };
}

export async function findWorkspaceDocxFiles(
  roots: string[],
  maxResults = 60,
  maxDepth = 4
): Promise<BrowseEntry[]> {
  const found: BrowseEntry[] = [];
  const visited = new Set<string>();

  async function walk(dir: string, depth: number) {
    if (depth > maxDepth || found.length >= maxResults) return;
    const key = process.platform === 'win32' ? dir.toLowerCase() : dir;
    if (visited.has(key)) return;
    visited.add(key);

    let items;
    try {
      items = await fs.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }

    for (const item of items) {
      if (found.length >= maxResults) break;
      if (SKIP_DIRS.has(item.name) || item.name.startsWith('.')) continue;

      const full = path.join(dir, item.name);
      if (item.isDirectory()) {
        await walk(full, depth + 1);
      } else if (item.isFile() && isDocxFilename(item.name)) {
        try {
          const st = await fs.stat(full);
          found.push({
            name: item.name,
            path: full,
            isDirectory: false,
            isDocx: true,
            sizeBytes: st.size,
            mtimeMs: Math.round(st.mtimeMs),
          });
        } catch {
          // ignore unreadable
        }
      }
    }
  }

  for (const root of roots) {
    if (!root) continue;
    await walk(path.normalize(root), 0);
  }

  found.sort((a, b) => (b.mtimeMs ?? 0) - (a.mtimeMs ?? 0));
  return found;
}
