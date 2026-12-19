import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { parseDocxBuffer } from './docx-parser.js';
import {
  browseDirectory,
  computeFileFingerprint,
  findWorkspaceDocxFiles,
  getQuickShortcuts,
  normalizeDocxPath,
  readDocxChunk,
  readFullDocxBuffer,
  validateDocxFile,
} from './file-service.js';
import { StateStore } from './state-store.js';
import type { DocSummary } from './types.js';

const APP_URI = 'ui://word-viewer/app.html';
const APP_MIME = 'text/html;profile=mcp-app';

function parseCliArgs(argv: string[]): { dataDir?: string; appHtml?: string } {
  let dataDir: string | undefined;
  let appHtml: string | undefined;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith('--data-dir=')) {
      dataDir = arg.slice('--data-dir='.length);
    } else if (arg === '--data-dir' && argv[i + 1]) {
      dataDir = argv[++i];
    } else if (arg.startsWith('--app-html=')) {
      appHtml = arg.slice('--app-html='.length);
    } else if (arg === '--app-html' && argv[i + 1]) {
      appHtml = argv[++i];
    }
  }
  return { dataDir, appHtml };
}

const cli = parseCliArgs(process.argv.slice(2));
const stateStore = new StateStore(cli.dataDir);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function resolveAppHtmlPath(): string {
  if (process.env.WORD_VIEWER_APP_HTML) {
    return path.resolve(process.env.WORD_VIEWER_APP_HTML);
  }
  if (cli.appHtml) {
    return path.resolve(cli.appHtml);
  }
  // When bundled to plugin/dist/server.mjs, app.html sits right next to it
  return path.resolve(__dirname, 'app.html');
}

async function loadAppHtml(): Promise<string> {
  const htmlPath = resolveAppHtmlPath();
  try {
    const html = await fs.readFile(htmlPath, 'utf-8');
    if (!html.trim()) {
      throw new Error(`UI HTML file is empty: ${htmlPath}`);
    }
    return html;
  } catch (err) {
    throw new Error(
      `Failed to load Word Viewer UI from ${htmlPath}: ${err instanceof Error ? err.message : String(err)}`
    );
  }
}

async function loadDocSummary(rawPath: string): Promise<DocSummary> {
  const { resolvedPath } = await validateDocxFile(rawPath);
  const [fp, buffer] = await Promise.all([
    computeFileFingerprint(resolvedPath),
    readFullDocxBuffer(resolvedPath),
  ]);
  const parsed = await parseDocxBuffer(buffer);
  return {
    filePath: resolvedPath,
    fileName: path.basename(resolvedPath),
    sizeBytes: fp.sizeBytes,
    mtimeMs: fp.mtimeMs,
    fingerprint: fp.fingerprint,
    ...parsed,
  };
}

function formatDocSummaryForModel(doc: DocSummary): string {
  const lines: string[] = [
    `Opened Word document in Word Viewer: ${doc.fileName}`,
    `Path: ${doc.filePath}`,
    `Stats: ${doc.stats.words} words, ${doc.stats.paragraphs} paragraphs, ${doc.stats.tables} tables, ${doc.stats.images} images` +
      (doc.stats.pagesReported ? `, ~${doc.stats.pagesReported} pages` : ''),
  ];
  if (doc.properties.title) lines.push(`Title: ${doc.properties.title}`);
  if (doc.properties.creator) lines.push(`Author: ${doc.properties.creator}`);
  if (doc.comments.length > 0) lines.push(`Comments: ${doc.comments.length}`);
  if (doc.revisions.length > 0) lines.push(`Tracked changes: ${doc.revisions.length}`);
  if (doc.outline.length > 0) {
    lines.push('Outline:');
    for (const item of doc.outline.slice(0, 30)) {
      lines.push(`${'  '.repeat(Math.max(0, item.level - 1))}- ${item.text}`);
    }
    if (doc.outline.length > 30) {
      lines.push(`  ... (${doc.outline.length - 30} more headings)`);
    }
  }
  return lines.join('\n');
}

function getWorkspaceDirs(): string[] {
  const dirs: string[] = [];
  if (process.env.ANTIGRAVITY_WORKSPACE_DIR) {
    dirs.push(process.env.ANTIGRAVITY_WORKSPACE_DIR);
  }
  const cwd = process.cwd();
  if (cwd && !dirs.includes(cwd)) {
    dirs.push(cwd);
  }
  return dirs;
}

const server = new McpServer(
  {
    name: 'word-viewer',
    version: '1.0.0',
  },
  {
    capabilities: {
      resources: {},
      tools: {},
    },
  }
);

// 1. Register MCP App UI resource
server.registerResource(
  'word-viewer-app',
  APP_URI,
  {
    title: 'Word Viewer',
    description: 'Interactive Microsoft Word (.docx) document viewer with live reload and AI context tools.',
    mimeType: APP_MIME,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async (uri) => {
    const html = await loadAppHtml();
    return {
      contents: [
        {
          uri: uri.toString(),
          mimeType: APP_MIME,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  }
);

// 2. Main UI Tool: open_word_document (aux_pane + global entrypoints, also callable by model to drive/refresh view)
server.registerTool(
  'open_word_document',
  {
    title: 'Word Viewer',
    description:
      'Open or refresh a Microsoft Word (.docx) document inside the interactive Word Viewer pane. Call with no arguments to open the viewer home screen, or pass filePath to load a specific document, jump to a heading, highlight a search query, or refresh after edits.',
    inputSchema: {
      filePath: z
        .string()
        .optional()
        .describe('Absolute or relative path to a local .docx file. Omit to open the Word Viewer home screen.'),
      heading: z
        .string()
        .optional()
        .describe('Optional heading text to scroll to after loading the document.'),
      searchQuery: z
        .string()
        .optional()
        .describe('Optional keyword to search and highlight inside the document.'),
      viewMode: z
        .enum(['page', 'reflow'])
        .optional()
        .describe('Optional rendering mode: "page" (faithful Word pages) or "reflow" (responsive reading).'),
      refresh: z
        .boolean()
        .optional()
        .describe('Set true to force-reload the currently viewed file after external edits.'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          {
            type: 'aux_pane',
            title: 'Word Viewer',
            hideFloatingComposer: true,
          },
          {
            type: 'global',
            title: 'Word Viewer',
          },
        ],
      },
    },
  },
  async (args) => {
    const preferences = await stateStore.getPreferences();
    const workspaceDirs = getWorkspaceDirs();

    if (!args.filePath || !args.filePath.trim()) {
      const [recentFiles, workspaceFiles, shortcuts] = await Promise.all([
        stateStore.getRecentFiles(),
        findWorkspaceDocxFiles(workspaceDirs, 50, 4),
        getQuickShortcuts(workspaceDirs),
      ]);

      return {
        content: [
          {
            type: 'text',
            text: `Word Viewer opened. Found ${workspaceFiles.length} .docx file(s) in workspace and ${recentFiles.length} recent file(s).`,
          },
        ],
        structuredContent: {
          mode: 'home',
          recentFiles,
          workspaceFiles,
          shortcuts,
          preferences,
          refreshToken: Date.now(),
        },
      };
    }

    try {
      const doc = await loadDocSummary(args.filePath);
      const recentFiles = await stateStore.recordRecentFile(doc.filePath, doc.sizeBytes);

      return {
        content: [
          {
            type: 'text',
            text: formatDocSummaryForModel(doc),
          },
        ],
        structuredContent: {
          mode: 'document',
          document: doc,
          targetHeading: args.heading,
          searchQuery: args.searchQuery,
          viewMode: args.viewMode ?? preferences.viewMode,
          forceRefresh: Boolean(args.refresh),
          refreshToken: Date.now(),
          recentFiles,
          preferences,
        },
      };
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      const [recentFiles, workspaceFiles, shortcuts] = await Promise.all([
        stateStore.getRecentFiles(),
        findWorkspaceDocxFiles(workspaceDirs, 30, 3),
        getQuickShortcuts(workspaceDirs),
      ]);
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `Failed to open Word document "${args.filePath}": ${message}`,
          },
        ],
        structuredContent: {
          mode: 'error',
          error: message,
          requestedPath: args.filePath,
          recentFiles,
          workspaceFiles,
          shortcuts,
          preferences,
          refreshToken: Date.now(),
        },
      };
    }
  }
);

// 3. Model-only helper: inspect_word_structure (lightweight structure/comments/revisions inspection without opening UI)
server.registerTool(
  'inspect_word_structure',
  {
    title: 'Inspect Word Structure',
    description:
      'Read a .docx file outline (headings), statistics, document properties, comments, and tracked changes without changing the open UI view.',
    inputSchema: {
      filePath: z.string().describe('Absolute or relative path to a .docx file.'),
    },
  },
  async ({ filePath }) => {
    try {
      const doc = await loadDocSummary(filePath);
      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(
              {
                filePath: doc.filePath,
                fileName: doc.fileName,
                properties: doc.properties,
                stats: doc.stats,
                outline: doc.outline,
                comments: doc.comments,
                revisions: doc.revisions,
              },
              null,
              2
            ),
          },
        ],
      };
    } catch (err) {
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `Failed to inspect Word document: ${err instanceof Error ? err.message : String(err)}`,
          },
        ],
      };
    }
  }
);

// =============================================================================
// App-Only Tools (visibility: ["app"]) — called by the MCP App UI directly
// =============================================================================

const APP_ONLY_META = {
  ui: {
    visibility: ['app'],
  },
};

server.registerTool(
  'app_open_file',
  {
    title: 'App: Open Local Word File',
    description: 'Open any local .docx path from the Word Viewer UI and return parsed metadata.',
    inputSchema: {
      filePath: z.string().describe('Path to the .docx file on disk.'),
    },
    _meta: APP_ONLY_META,
  },
  async ({ filePath }) => {
    try {
      const doc = await loadDocSummary(filePath);
      const recentFiles = await stateStore.recordRecentFile(doc.filePath, doc.sizeBytes);
      return {
        content: [{ type: 'text', text: `Loaded ${doc.fileName}` }],
        structuredContent: {
          ok: true,
          document: doc,
          recentFiles,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
        structuredContent: {
          ok: false,
          error: err instanceof Error ? err.message : String(err),
        },
      };
    }
  }
);

server.registerTool(
  'app_read_docx_chunk',
  {
    title: 'App: Read DOCX Binary Chunk',
    description: 'Read a base64-encoded binary chunk of a local .docx file for rendering.',
    inputSchema: {
      filePath: z.string(),
      offset: z.number().int().min(0).optional(),
      chunkSize: z.number().int().min(16384).max(2097152).optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ filePath, offset = 0, chunkSize = 512 * 1024 }) => {
    try {
      const { resolvedPath } = await validateDocxFile(filePath);
      const chunk = await readDocxChunk(resolvedPath, offset, chunkSize);
      return {
        content: [{ type: 'text', text: `Chunk ${chunk.offset}+${chunk.bytesRead}/${chunk.totalBytes}` }],
        structuredContent: {
          ok: true,
          ...chunk,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
        structuredContent: {
          ok: false,
          error: err instanceof Error ? err.message : String(err),
        },
      };
    }
  }
);

server.registerTool(
  'app_check_file_status',
  {
    title: 'App: Check File Change Status',
    description: 'Lightweight stat + fingerprint check for live auto-reload when a .docx file is edited externally.',
    inputSchema: {
      filePath: z.string(),
      lastFingerprint: z.string().optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ filePath, lastFingerprint }) => {
    try {
      const resolvedPath = normalizeDocxPath(filePath);
      const fp = await computeFileFingerprint(resolvedPath);
      const changed = Boolean(lastFingerprint && fp.fingerprint !== lastFingerprint);
      return {
        content: [{ type: 'text', text: changed ? 'changed' : 'unchanged' }],
        structuredContent: {
          ok: true,
          exists: true,
          changed,
          ...fp,
        },
      };
    } catch (err) {
      const code = (err as NodeJS.ErrnoException)?.code;
      return {
        content: [{ type: 'text', text: code === 'ENOENT' ? 'missing' : 'error' }],
        structuredContent: {
          ok: false,
          exists: code !== 'ENOENT',
          changed: false,
          error: err instanceof Error ? err.message : String(err),
        },
      };
    }
  }
);

server.registerTool(
  'app_browse_directory',
  {
    title: 'App: Browse Local Directory',
    description: 'List folders and .docx files in any local directory (or Windows drive roots).',
    inputSchema: {
      dirPath: z.string().optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ dirPath }) => {
    try {
      const result = await browseDirectory(dirPath, getWorkspaceDirs());
      return {
        content: [{ type: 'text', text: `Listed ${result.entries.length} entries in ${result.currentPath}` }],
        structuredContent: {
          ok: true,
          ...result,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [{ type: 'text', text: err instanceof Error ? err.message : String(err) }],
        structuredContent: {
          ok: false,
          error: err instanceof Error ? err.message : String(err),
        },
      };
    }
  }
);

server.registerTool(
  'app_list_home',
  {
    title: 'App: List Home Files',
    description: 'Return recent files, workspace .docx files, quick shortcuts, and viewer preferences.',
    inputSchema: {},
    _meta: APP_ONLY_META,
  },
  async () => {
    const workspaceDirs = getWorkspaceDirs();
    const [recentFiles, workspaceFiles, shortcuts, preferences] = await Promise.all([
      stateStore.getRecentFiles(),
      findWorkspaceDocxFiles(workspaceDirs, 60, 4),
      getQuickShortcuts(workspaceDirs),
      stateStore.getPreferences(),
    ]);
    return {
      content: [{ type: 'text', text: 'Home state loaded' }],
      structuredContent: {
        ok: true,
        recentFiles,
        workspaceFiles,
        shortcuts,
        preferences,
      },
    };
  }
);

server.registerTool(
  'app_save_preferences',
  {
    title: 'App: Save Preferences',
    description: 'Persist viewer preferences such as viewMode, zoom, liveWatch, and side panel state.',
    inputSchema: {
      viewMode: z.enum(['page', 'reflow']).optional(),
      zoom: z.number().min(50).max(250).optional(),
      liveWatch: z.boolean().optional(),
      showSidePanel: z.boolean().optional(),
    },
    _meta: APP_ONLY_META,
  },
  async (patch) => {
    const preferences = await stateStore.updatePreferences(patch);
    return {
      content: [{ type: 'text', text: 'Preferences saved' }],
      structuredContent: {
        ok: true,
        preferences,
      },
    };
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('[word-viewer] Fatal server error:', err);
  process.exit(1);
});
