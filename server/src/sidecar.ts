import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
// Antigravity injects `sidecar_sdk` at runtime when launching a plugin sidecar.
// eslint-disable-next-line @typescript-eslint/ban-ts-comment
// @ts-ignore
import { SidecarApp, Response } from 'sidecar_sdk';
import {
  docxBufferToMarkdown,
  exportDocxToPdfNative,
  exportMarkdownFileToDocx,
  exportReviewReportFile,
  resolveExportOutputPath,
  writeExportFile,
} from './export-service.js';
import type { DocxPreset } from './md-to-docx.js';
import type {
  BrowseEntry,
  BrowseResult,
  PersistedState,
  QuickShortcut,
  ViewerPreferences,
} from './types.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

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

const DEFAULT_PREFS: ViewerPreferences = {
  viewMode: 'page',
  zoom: 100,
  liveWatch: true,
  showSidePanel: true,
};

function resolveDataFile(): string {
  const baseDir =
    process.env.ANTIGRAVITY_PLUGIN_DATA ||
    process.env.ANTIGRAVITY_EXECUTABLE_DATA_DIR ||
    path.join(os.homedir(), '.gemini', 'word-viewer-data');
  return path.join(baseDir, 'state.json');
}

function readStateSync(): PersistedState {
  try {
    const raw = fs.readFileSync(resolveDataFile(), 'utf-8');
    const parsed = JSON.parse(raw) as Partial<PersistedState>;
    return {
      recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles.slice(0, 20) : [],
      preferences: { ...DEFAULT_PREFS, ...(parsed.preferences ?? {}) },
    };
  } catch {
    return {
      recentFiles: [],
      preferences: { ...DEFAULT_PREFS },
    };
  }
}

function writeStateSync(state: PersistedState): void {
  try {
    const file = resolveDataFile();
    fs.mkdirSync(path.dirname(file), { recursive: true });
    const tmp = `${file}.tmp-${process.pid}-${Date.now()}`;
    fs.writeFileSync(tmp, JSON.stringify(state, null, 2), 'utf-8');
    fs.renameSync(tmp, file);
  } catch {
    // Non-fatal if data dir is read-only
  }
}

function recordRecentSync(filePath: string, sizeBytes?: number): PersistedState {
  const state = readStateSync();
  const key = process.platform === 'win32' ? filePath.toLowerCase() : filePath;
  const entry = {
    filePath,
    fileName: path.basename(filePath),
    lastOpenedAt: new Date().toISOString(),
    sizeBytes,
  };
  state.recentFiles = [
    entry,
    ...state.recentFiles.filter((r) => {
      const rk = process.platform === 'win32' ? r.filePath.toLowerCase() : r.filePath;
      return rk !== key;
    }),
  ].slice(0, 20);
  writeStateSync(state);
  return state;
}

function normalizePath(rawPath: string): string {
  let cleaned = String(rawPath ?? '').trim();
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
      // ignore
    }
  }
  if (cleaned.startsWith('~')) {
    cleaned = path.join(os.homedir(), cleaned.slice(1));
  }
  return path.normalize(cleaned);
}

function isDocxName(name: string): boolean {
  return name.toLowerCase().endsWith('.docx') && !name.startsWith('~$');
}

function computeFingerprintSync(filePath: string): {
  sizeBytes: number;
  mtimeMs: number;
  fingerprint: string;
} {
  const fd = fs.openSync(filePath, 'r');
  try {
    const stat = fs.fstatSync(fd);
    const sample = 65536;
    const hash = crypto.createHash('sha256');
    if (stat.size <= sample * 2) {
      const buf = Buffer.alloc(stat.size);
      if (stat.size > 0) fs.readSync(fd, buf, 0, stat.size, 0);
      hash.update(buf);
    } else {
      const head = Buffer.alloc(sample);
      const tail = Buffer.alloc(sample);
      fs.readSync(fd, head, 0, sample, 0);
      fs.readSync(fd, tail, 0, sample, stat.size - sample);
      hash.update(head);
      hash.update(tail);
    }
    const mtimeMs = Math.round(stat.mtimeMs);
    return {
      sizeBytes: stat.size,
      mtimeMs,
      fingerprint: `${mtimeMs}:${stat.size}:${hash.digest('hex').slice(0, 16)}`,
    };
  } finally {
    fs.closeSync(fd);
  }
}

function parseWorkspaceParam(raw?: string): string[] {
  const dirs: string[] = [];
  if (raw) {
    for (const item of String(raw).split('\n')) {
      const t = item.trim();
      if (!t) continue;
      const norm = normalizePath(t);
      if (norm && !dirs.includes(norm)) dirs.push(norm);
    }
  }
  if (process.env.ANTIGRAVITY_WORKSPACE_DIR) {
    const envDir = normalizePath(process.env.ANTIGRAVITY_WORKSPACE_DIR);
    if (envDir && !dirs.includes(envDir)) dirs.push(envDir);
  }
  return dirs;
}

function getShortcutsSync(workspaceDirs: string[] = []): QuickShortcut[] {
  const shortcuts: QuickShortcut[] = [];
  const seen = new Set<string>();
  const addIfDir = (label: string, target: string) => {
    const norm = path.normalize(target);
    const key = process.platform === 'win32' ? norm.toLowerCase() : norm;
    if (seen.has(key)) return;
    try {
      if (fs.statSync(norm).isDirectory()) {
        seen.add(key);
        shortcuts.push({ label, path: norm });
      }
    } catch {
      // ignore
    }
  };

  for (const ws of workspaceDirs) {
    addIfDir(`Workspace (${path.basename(ws) || ws})`, ws);
  }
  const home = os.homedir();
  addIfDir('Desktop', path.join(home, 'Desktop'));
  addIfDir('Documents', path.join(home, 'Documents'));
  addIfDir('Downloads', path.join(home, 'Downloads'));
  addIfDir('Home', home);

  if (process.platform === 'win32') {
    shortcuts.push({ label: 'This PC (Drives)', path: '__ROOT__' });
  } else {
    shortcuts.push({ label: 'Root (/)', path: '/' });
  }
  return shortcuts;
}

function listWindowsDrivesSync(): BrowseEntry[] {
  const entries: BrowseEntry[] = [];
  for (const ch of 'ABCDEFGHIJKLMNOPQRSTUVWXYZ') {
    const p = `${ch}:\\`;
    try {
      fs.accessSync(p);
      entries.push({ name: p, path: p, isDirectory: true, isDocx: false });
    } catch {
      // drive absent
    }
  }
  return entries;
}

function browseSync(rawDir?: string, workspaceDirs: string[] = []): BrowseResult {
  const shortcuts = getShortcutsSync(workspaceDirs);
  const trimmed = String(rawDir ?? '').trim();

  if (process.platform === 'win32' && trimmed === '__ROOT__') {
    return {
      currentPath: '__ROOT__',
      parentPath: null,
      shortcuts,
      entries: listWindowsDrivesSync(),
    };
  }

  const resolved = trimmed
    ? normalizePath(trimmed)
    : shortcuts[0]?.path || os.homedir();

  const items = fs.readdirSync(resolved, { withFileTypes: true });
  const entries: BrowseEntry[] = [];

  for (const d of items) {
    if (SKIP_DIRS.has(d.name) || d.name.startsWith('~$')) continue;
    const full = path.join(resolved, d.name);
    if (d.isDirectory()) {
      entries.push({ name: d.name, path: full, isDirectory: true, isDocx: false });
    } else if (d.isFile() && isDocxName(d.name)) {
      try {
        const st = fs.statSync(full);
        entries.push({
          name: d.name,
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

  entries.sort((a, b) => {
    if (a.isDirectory !== b.isDirectory) return a.isDirectory ? -1 : 1;
    return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
  });

  let parentPath: string | null = path.dirname(resolved);
  if (parentPath === resolved) {
    parentPath = process.platform === 'win32' ? '__ROOT__' : null;
  }

  return { currentPath: resolved, parentPath, shortcuts, entries };
}

function findWorkspaceDocxSync(roots: string[], maxResults = 50, maxDepth = 4): BrowseEntry[] {
  const found: BrowseEntry[] = [];
  const visited = new Set<string>();

  function walk(dir: string, depth: number) {
    if (depth > maxDepth || found.length >= maxResults) return;
    const key = process.platform === 'win32' ? dir.toLowerCase() : dir;
    if (visited.has(key)) return;
    visited.add(key);

    let items: fs.Dirent[];
    try {
      items = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }

    for (const item of items) {
      if (found.length >= maxResults) break;
      if (SKIP_DIRS.has(item.name) || item.name.startsWith('.')) continue;
      const full = path.join(dir, item.name);
      if (item.isDirectory()) {
        walk(full, depth + 1);
      } else if (item.isFile() && isDocxName(item.name)) {
        try {
          const st = fs.statSync(full);
          found.push({
            name: item.name,
            path: full,
            isDirectory: false,
            isDocx: true,
            sizeBytes: st.size,
            mtimeMs: Math.round(st.mtimeMs),
          });
        } catch {
          // ignore
        }
      }
    }
  }

  for (const r of roots) {
    if (r) walk(path.normalize(r), 0);
  }
  found.sort((a, b) => (b.mtimeMs ?? 0) - (a.mtimeMs ?? 0));
  return found;
}

const publicDir = path.join(__dirname, 'public');

function readPublicFile(relName: string): string {
  return fs.readFileSync(path.join(publicDir, relName), 'utf-8');
}

const app = new SidecarApp();

app.page('/', () => readPublicFile('index.html'));
app.page('/index.html', () => readPublicFile('index.html'));

app.api(
  '/wv-app.js',
  () =>
    new Response(readPublicFile('wv-app.js'), {
      contentType: 'application/javascript; charset=utf-8',
      headers: { 'Cache-Control': 'no-cache' },
    }),
  'GET'
);

app.api(
  '/wv-app.css',
  () =>
    new Response(readPublicFile('wv-app.css'), {
      contentType: 'text/css; charset=utf-8',
      headers: { 'Cache-Control': 'no-cache' },
    }),
  'GET'
);

app.api(
  '/api/home',
  (data: Record<string, string>) => {
    const state = readStateSync();
    const wsDirs = parseWorkspaceParam(data?.workspaces);
    const workspaceFiles = findWorkspaceDocxSync(wsDirs, 50, 4);
    return {
      ok: true,
      recentFiles: state.recentFiles,
      workspaceFiles,
      shortcuts: getShortcutsSync(wsDirs),
      preferences: state.preferences,
    };
  },
  'GET'
);

app.api(
  '/api/file',
  (data: Record<string, string>) => {
    const raw = data?.path || data?.file || '';
    if (!raw) {
      return new Response(JSON.stringify({ ok: false, error: 'Missing path parameter' }), {
        status: 400,
        contentType: 'application/json',
      });
    }
    try {
      const resolved = normalizePath(raw);
      if (!resolved.toLowerCase().endsWith('.docx')) {
        return new Response(
          JSON.stringify({ ok: false, error: `Only .docx files are supported: ${path.basename(resolved)}` }),
          { status: 400, contentType: 'application/json' }
        );
      }
      const stat = fs.statSync(resolved);
      if (!stat.isFile()) {
        return new Response(JSON.stringify({ ok: false, error: 'Not a file' }), {
          status: 404,
          contentType: 'application/json',
        });
      }
      const fp = computeFingerprintSync(resolved);
      const buf = fs.readFileSync(resolved);
      recordRecentSync(resolved, fp.sizeBytes);
      return new Response(buf, {
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        headers: {
          'Cache-Control': 'no-store',
          'X-Word-File-Path': encodeURIComponent(resolved),
          'X-Word-File-Name': encodeURIComponent(path.basename(resolved)),
          'X-Word-Fingerprint': fp.fingerprint,
          'X-Word-Mtime': String(fp.mtimeMs),
          'X-Word-Size': String(fp.sizeBytes),
        },
      });
    } catch (err) {
      return new Response(
        JSON.stringify({ ok: false, error: err instanceof Error ? err.message : String(err) }),
        { status: 404, contentType: 'application/json' }
      );
    }
  },
  'GET'
);

app.api(
  '/api/status',
  (data: Record<string, string>) => {
    const raw = data?.path || '';
    const lastFingerprint = data?.fingerprint || '';
    if (!raw) return { ok: false, exists: false, changed: false };
    try {
      const resolved = normalizePath(raw);
      const fp = computeFingerprintSync(resolved);
      return {
        ok: true,
        exists: true,
        changed: Boolean(lastFingerprint && fp.fingerprint !== lastFingerprint),
        ...fp,
      };
    } catch (err) {
      const code = (err as NodeJS.ErrnoException)?.code;
      return {
        ok: false,
        exists: code !== 'ENOENT',
        changed: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  },
  'GET'
);

app.api(
  '/api/browse',
  (data: Record<string, string>) => {
    try {
      const wsDirs = parseWorkspaceParam(data?.workspaces);
      return {
        ok: true,
        ...browseSync(data?.dir, wsDirs),
      };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }
  },
  'GET'
);

app.api(
  '/api/mkdir',
  (data: Record<string, string>) => {
    try {
      const parentDir = String(data?.parentDir ?? '').trim();
      const rawName = String(data?.folderName ?? '').trim();
      const safeName = rawName.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
      if (!parentDir || parentDir === '__ROOT__') {
        throw new Error('请先进入具体盘符或文件夹再新建子文件夹');
      }
      if (!safeName || safeName === '.' || safeName === '..') {
        throw new Error('无效的文件夹名称');
      }
      const targetDir = path.join(normalizePath(parentDir), safeName);
      fs.mkdirSync(targetDir, { recursive: true });
      return { ok: true, createdPath: targetDir };
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  },
  'POST'
);

app.api(
  '/api/prefs',
  (data: Record<string, string>) => {
    const state = readStateSync();
    if (data?.viewMode === 'page' || data?.viewMode === 'reflow') {
      state.preferences.viewMode = data.viewMode;
    }
    if (data?.zoom && !Number.isNaN(Number(data.zoom))) {
      state.preferences.zoom = Math.min(250, Math.max(50, Number(data.zoom)));
    }
    if (data?.liveWatch === 'true' || data?.liveWatch === 'false') {
      state.preferences.liveWatch = data.liveWatch === 'true';
    }
    if (data?.showSidePanel === 'true' || data?.showSidePanel === 'false') {
      state.preferences.showSidePanel = data.showSidePanel === 'true';
    }
    writeStateSync(state);
    return { ok: true, preferences: state.preferences };
  },
  'GET'
);

app.api(
  '/api/export',
  async (data: Record<string, string>) => {
    try {
      const format = data?.format as 'docx_copy' | 'md' | 'html' | 'pdf';
      const filePath = data?.filePath;
      const fileName = data?.fileName;
      const uploadedBase64 = data?.uploadedBase64;
      const htmlContent = data?.htmlContent;
      const outputPath = data?.outputPath;
      const wsDirs = parseWorkspaceParam(data?.workspaces);

      let sourcePath: string | undefined;
      let sourceBuf: Buffer | undefined;
      if (filePath && !filePath.startsWith('[')) {
        sourcePath = normalizePath(filePath);
        if (format !== 'html') {
          sourceBuf = fs.readFileSync(sourcePath);
        }
      } else if (uploadedBase64) {
        sourceBuf = Buffer.from(uploadedBase64, 'base64');
      }

      const rawName = fileName || (sourcePath ? path.basename(sourcePath) : 'document.docx');
      const stem = path.basename(rawName, path.extname(rawName));

      if (format === 'html') {
        if (!htmlContent) throw new Error('Missing rendered HTML content');
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: wsDirs[0],
          defaultStem: stem,
          ext: '.html',
        });
        await writeExportFile(target, htmlContent);
        return { ok: true, outputPath: target, format };
      }

      if (!sourceBuf) throw new Error('无法读取源 .docx 文件内容');

      if (format === 'docx_copy') {
        const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: wsDirs[0],
          defaultStem: `${stem}_${stamp}`,
          ext: '.docx',
        });
        await writeExportFile(target, sourceBuf);
        return { ok: true, outputPath: target, format };
      }

      if (format === 'md') {
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: wsDirs[0],
          defaultStem: stem,
          ext: '.md',
        });
        const md = await docxBufferToMarkdown(sourceBuf);
        await writeExportFile(target, md);
        return { ok: true, outputPath: target, format };
      }

      // Native PDF export
      let pdfSourcePath = sourcePath;
      let tmpFile: string | undefined;
      if (!pdfSourcePath) {
        tmpFile = path.join(os.tmpdir(), `wv-sidecar-upload-${Date.now()}.docx`);
        await writeExportFile(tmpFile, sourceBuf);
        pdfSourcePath = tmpFile;
      }
      try {
        const targetPdf = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: wsDirs[0],
          defaultStem: stem,
          ext: '.pdf',
        });
        const pdfRes = await exportDocxToPdfNative(pdfSourcePath, targetPdf);
        if (!pdfRes.ok) {
          return { ok: false, fallback: 'print', error: pdfRes.error };
        }
        return { ok: true, outputPath: pdfRes.outputPath, engine: pdfRes.engine, format: 'pdf' };
      } finally {
        if (tmpFile) fs.rmSync(tmpFile, { force: true });
      }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  },
  'POST'
);

app.api(
  '/api/export-review',
  async (data: Record<string, string>) => {
    try {
      const format = (data?.format === 'md' ? 'md' : 'docx') as 'md' | 'docx';
      const filePath = data?.filePath;
      const fileName = data?.fileName;
      const uploadedBase64 = data?.uploadedBase64;
      const outputPath = data?.outputPath;
      const wsDirs = parseWorkspaceParam(data?.workspaces);

      let sourcePath = filePath || '[已拖入]';
      let sourceBuf: Buffer;
      if (filePath && !filePath.startsWith('[')) {
        sourcePath = normalizePath(filePath);
        sourceBuf = fs.readFileSync(sourcePath);
      } else if (uploadedBase64) {
        sourceBuf = Buffer.from(uploadedBase64, 'base64');
      } else {
        throw new Error('未找到源文档内容');
      }

      const res = await exportReviewReportFile({
        sourceBuffer: sourceBuf,
        sourceFilePath: sourcePath,
        sourceFileName: fileName || path.basename(sourcePath),
        format,
        outputPath,
        fallbackDir: wsDirs[0],
      });
      return { ok: true, outputPath: res.outputPath, format };
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  },
  'POST'
);

app.api(
  '/api/md-to-docx',
  async (data: Record<string, string>) => {
    try {
      const markdown = String(data?.markdown ?? '');
      if (!markdown.trim()) throw new Error('Markdown 内容不能为空');
      const wsDirs = parseWorkspaceParam(data?.workspaces);
      const preset = (['academic', 'business', 'minimal'].includes(data?.preset)
        ? data.preset
        : 'academic') as DocxPreset;
      const res = await exportMarkdownFileToDocx({
        markdown,
        outputPath: data?.outputPath,
        title: data?.title,
        author: data?.author,
        preset,
        fallbackDir: wsDirs[0],
      });
      recordRecentSync(res.outputPath, res.buffer.byteLength);
      return { ok: true, outputPath: res.outputPath };
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  },
  'POST'
);

app.run();
