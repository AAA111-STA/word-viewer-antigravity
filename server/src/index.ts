import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { parseDocxBuffer } from './docx-parser.js';
import {
  docxBufferToMarkdown,
  exportDocxToPdfNative,
  exportMarkdownFileToDocx,
  exportReviewReportFile,
  resolveExportOutputPath,
  writeExportFile,
} from './export-service.js';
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
    version: '1.1.0',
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

// 4. Model + UI Tool: export_markdown_to_docx (Markdown + LaTeX math -> native .docx & live preview!)
server.registerTool(
  'export_markdown_to_docx',
  {
    title: 'Export Markdown to Word (.docx)',
    description:
      'Convert Markdown content (including headings, GFM tables, lists, blockquotes, code blocks, and LaTeX $...$ / $$...$$ math formulas) into a cleanly formatted native Microsoft Word (.docx) file with editable OMML equations and academic three-line tables, and immediately open it in Word Viewer.',
    inputSchema: {
      markdown: z
        .string()
        .min(1)
        .describe('Markdown text to export to .docx. Supports LaTeX math ($...$ and $$...$$) and GFM tables.'),
      outputPath: z
        .string()
        .optional()
        .describe('Optional destination .docx file path. Defaults to workspace or Documents folder.'),
      title: z
        .string()
        .optional()
        .describe('Optional document title (inserted as centered H1 if markdown does not start with # ).'),
      author: z.string().optional().describe('Optional document author metadata.'),
      preset: z
        .enum(['academic', 'business', 'minimal'])
        .optional()
        .describe('Style preset: "academic" (default, three-line tables + Times/Songti), "business", or "minimal".'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
    },
  },
  async (args) => {
    try {
      const workspaceDirs = getWorkspaceDirs();
      const { outputPath } = await exportMarkdownFileToDocx({
        markdown: args.markdown,
        outputPath: args.outputPath,
        title: args.title,
        author: args.author,
        preset: args.preset ?? 'academic',
        fallbackDir: workspaceDirs[0],
      });
      const doc = await loadDocSummary(outputPath);
      const [recentFiles, preferences] = await Promise.all([
        stateStore.recordRecentFile(doc.filePath, doc.sizeBytes),
        stateStore.getPreferences(),
      ]);

      return {
        content: [
          {
            type: 'text',
            text: `Successfully exported Markdown to Word (.docx):\n${formatDocSummaryForModel(doc)}`,
          },
        ],
        structuredContent: {
          mode: 'document',
          document: doc,
          forceRefresh: true,
          refreshToken: Date.now(),
          recentFiles,
          preferences,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `Failed to export Markdown to .docx: ${err instanceof Error ? err.message : String(err)}`,
          },
        ],
      };
    }
  }
);

// 5. Model Tool: export_word_review_report (Outline + Comments + Tracked Changes -> .md or .docx)
server.registerTool(
  'export_word_review_report',
  {
    title: 'Export Word Review Report',
    description:
      'Export a .docx file outline, metadata stats, comments, and tracked changes (insertions/deletions) into a standalone Markdown (.md) or Word (.docx) review report.',
    inputSchema: {
      filePath: z.string().describe('Path to the source .docx document.'),
      format: z
        .enum(['docx', 'md'])
        .optional()
        .describe('Output format: "docx" (default) or "md".'),
      outputPath: z
        .string()
        .optional()
        .describe('Optional output file path. Defaults to "<source>_审阅报告.<ext>" next to the source document.'),
    },
  },
  async ({ filePath, format = 'docx', outputPath }) => {
    try {
      const { resolvedPath } = await validateDocxFile(filePath);
      const sourceBuffer = await readFullDocxBuffer(resolvedPath);
      const res = await exportReviewReportFile({
        sourceBuffer,
        sourceFilePath: resolvedPath,
        sourceFileName: path.basename(resolvedPath),
        format,
        outputPath,
        fallbackDir: getWorkspaceDirs()[0],
      });
      return {
        content: [
          {
            type: 'text',
            text: `Exported review report (${format.toUpperCase()}) to: ${res.outputPath}`,
          },
        ],
        structuredContent: {
          ok: true,
          outputPath: res.outputPath,
          format,
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `Failed to export review report: ${err instanceof Error ? err.message : String(err)}`,
          },
        ],
      };
    }
  }
);

// 6. Model Tool: export_word_as (Convert existing .docx -> .md / .pdf / .docx copy)
server.registerTool(
  'export_word_as',
  {
    title: 'Export Word Document As Format',
    description:
      'Export an existing .docx file to Markdown (.md with LaTeX math), PDF (.pdf via Office/LibreOffice if installed), or a timestamped .docx copy.',
    inputSchema: {
      filePath: z.string().describe('Path to the source .docx file.'),
      format: z.enum(['md', 'pdf', 'docx_copy']).describe('Target export format.'),
      outputPath: z.string().optional().describe('Optional destination file path.'),
    },
  },
  async ({ filePath, format, outputPath }) => {
    try {
      const { resolvedPath } = await validateDocxFile(filePath);
      const stem = path.basename(resolvedPath, path.extname(resolvedPath));

      if (format === 'docx_copy') {
        const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: resolvedPath,
          fallbackDir: getWorkspaceDirs()[0],
          defaultStem: `${stem}_copy_${stamp}`,
          ext: '.docx',
        });
        const buf = await readFullDocxBuffer(resolvedPath);
        await writeExportFile(target, buf);
        return {
          content: [{ type: 'text', text: `Saved .docx copy to: ${target}` }],
          structuredContent: { ok: true, outputPath: target, format },
        };
      }

      if (format === 'md') {
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: resolvedPath,
          fallbackDir: getWorkspaceDirs()[0],
          defaultStem: stem,
          ext: '.md',
        });
        const buf = await readFullDocxBuffer(resolvedPath);
        const md = await docxBufferToMarkdown(buf);
        await writeExportFile(target, md);
        return {
          content: [{ type: 'text', text: `Exported Markdown to: ${target}` }],
          structuredContent: { ok: true, outputPath: target, format },
        };
      }

      const targetPdf = resolveExportOutputPath({
        requestedPath: outputPath,
        sourceFilePath: resolvedPath,
        fallbackDir: getWorkspaceDirs()[0],
        defaultStem: stem,
        ext: '.pdf',
      });
      const pdfRes = await exportDocxToPdfNative(resolvedPath, targetPdf);
      if (!pdfRes.ok) {
        return {
          isError: true,
          content: [{ type: 'text', text: pdfRes.error || 'PDF export unavailable' }],
          structuredContent: { ok: false, error: pdfRes.error, fallback: 'print' },
        };
      }
      return {
        content: [
          {
            type: 'text',
            text: `Exported PDF (${pdfRes.engine}) to: ${pdfRes.outputPath}`,
          },
        ],
        structuredContent: {
          ok: true,
          outputPath: pdfRes.outputPath,
          engine: pdfRes.engine,
          format: 'pdf',
        },
      };
    } catch (err) {
      return {
        isError: true,
        content: [
          {
            type: 'text',
            text: `Export failed: ${err instanceof Error ? err.message : String(err)}`,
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
  'app_create_directory',
  {
    title: 'App: Create Local Directory',
    description: 'Create a new folder inside a local directory for saving exported files.',
    inputSchema: {
      parentDir: z.string(),
      folderName: z.string().min(1),
    },
    _meta: APP_ONLY_META,
  },
  async ({ parentDir, folderName }) => {
    try {
      const safeName = folderName.trim().replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
      if (!safeName || safeName === '.' || safeName === '..') {
        throw new Error('无效的文件夹名称');
      }
      const base = normalizeDocxPath(parentDir);
      const targetDir = path.join(base, safeName);
      await fs.mkdir(targetDir, { recursive: true });
      return {
        content: [{ type: 'text', text: `Created directory ${targetDir}` }],
        structuredContent: {
          ok: true,
          createdPath: targetDir,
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

server.registerTool(
  'app_export_document',
  {
    title: 'App: Export Current Word Document',
    description: 'Export current Word document to docx_copy, md, html, or pdf from the viewer UI.',
    inputSchema: {
      filePath: z.string().optional(),
      fileName: z.string().optional(),
      uploadedBase64: z.string().optional(),
      htmlContent: z.string().optional(),
      format: z.enum(['docx_copy', 'md', 'html', 'pdf']),
      outputPath: z.string().optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ filePath, fileName, uploadedBase64, htmlContent, format, outputPath }) => {
    try {
      const workspaceDirs = getWorkspaceDirs();
      let sourcePath: string | undefined;
      let sourceBuf: Buffer | undefined;

      if (filePath && !filePath.startsWith('[')) {
        const validated = await validateDocxFile(filePath);
        sourcePath = validated.resolvedPath;
        if (format !== 'html') {
          sourceBuf = await readFullDocxBuffer(sourcePath);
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
          fallbackDir: workspaceDirs[0],
          defaultStem: stem,
          ext: '.html',
        });
        await writeExportFile(target, htmlContent);
        return {
          content: [{ type: 'text', text: `Exported HTML to ${target}` }],
          structuredContent: { ok: true, outputPath: target, format },
        };
      }

      if (!sourceBuf) {
        throw new Error('无法读取源 .docx 文件内容');
      }

      if (format === 'docx_copy') {
        const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: workspaceDirs[0],
          defaultStem: `${stem}_${stamp}`,
          ext: '.docx',
        });
        await writeExportFile(target, sourceBuf);
        return {
          content: [{ type: 'text', text: `Saved .docx copy to ${target}` }],
          structuredContent: { ok: true, outputPath: target, format },
        };
      }

      if (format === 'md') {
        const target = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: workspaceDirs[0],
          defaultStem: stem,
          ext: '.md',
        });
        const md = await docxBufferToMarkdown(sourceBuf);
        await writeExportFile(target, md);
        return {
          content: [{ type: 'text', text: `Exported Markdown to ${target}` }],
          structuredContent: { ok: true, outputPath: target, format },
        };
      }

      // Native PDF export (if uploaded file, write temp docx first)
      let pdfSourcePath = sourcePath;
      let tmpFile: string | undefined;
      if (!pdfSourcePath) {
        tmpFile = path.join(os.tmpdir(), `wv-upload-${Date.now()}.docx`);
        await writeExportFile(tmpFile, sourceBuf);
        pdfSourcePath = tmpFile;
      }
      try {
        const targetPdf = resolveExportOutputPath({
          requestedPath: outputPath,
          sourceFilePath: sourcePath,
          fallbackDir: workspaceDirs[0],
          defaultStem: stem,
          ext: '.pdf',
        });
        const pdfRes = await exportDocxToPdfNative(pdfSourcePath, targetPdf);
        if (!pdfRes.ok) {
          return {
            content: [{ type: 'text', text: pdfRes.error || 'Fallback to print' }],
            structuredContent: {
              ok: false,
              fallback: 'print',
              error: pdfRes.error,
            },
          };
        }
        return {
          content: [{ type: 'text', text: `Exported PDF to ${pdfRes.outputPath}` }],
          structuredContent: {
            ok: true,
            outputPath: pdfRes.outputPath,
            engine: pdfRes.engine,
            format: 'pdf',
          },
        };
      } finally {
        if (tmpFile) await fs.rm(tmpFile, { force: true }).catch(() => {});
      }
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
  'app_export_review_report',
  {
    title: 'App: Export Review Report',
    description: 'Export outline, comments, and tracked changes of the current document to Markdown or Word.',
    inputSchema: {
      filePath: z.string().optional(),
      fileName: z.string().optional(),
      uploadedBase64: z.string().optional(),
      format: z.enum(['docx', 'md']),
      outputPath: z.string().optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ filePath, fileName, uploadedBase64, format, outputPath }) => {
    try {
      let sourcePath = filePath || '[已拖入]';
      let sourceBuf: Buffer;
      if (filePath && !filePath.startsWith('[')) {
        const v = await validateDocxFile(filePath);
        sourcePath = v.resolvedPath;
        sourceBuf = await readFullDocxBuffer(sourcePath);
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
        fallbackDir: getWorkspaceDirs()[0],
      });
      return {
        content: [{ type: 'text', text: `Exported review report to ${res.outputPath}` }],
        structuredContent: {
          ok: true,
          outputPath: res.outputPath,
          format,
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
  'app_markdown_to_docx',
  {
    title: 'App: Create Word Document from Markdown',
    description: 'Generate a formatted .docx from Markdown (with LaTeX math and three-line tables) and return its metadata.',
    inputSchema: {
      markdown: z.string().min(1),
      outputPath: z.string().optional(),
      title: z.string().optional(),
      author: z.string().optional(),
      preset: z.enum(['academic', 'business', 'minimal']).optional(),
    },
    _meta: APP_ONLY_META,
  },
  async ({ markdown, outputPath, title, author, preset }) => {
    try {
      const { outputPath: savedPath } = await exportMarkdownFileToDocx({
        markdown,
        outputPath,
        title,
        author,
        preset: preset ?? 'academic',
        fallbackDir: getWorkspaceDirs()[0],
      });
      const doc = await loadDocSummary(savedPath);
      const recentFiles = await stateStore.recordRecentFile(doc.filePath, doc.sizeBytes);
      return {
        content: [{ type: 'text', text: `Created ${doc.fileName}` }],
        structuredContent: {
          ok: true,
          outputPath: savedPath,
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

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('[word-viewer] Fatal server error:', err);
  process.exit(1);
});
