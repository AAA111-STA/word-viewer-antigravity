import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps/app-with-deps';
import { parseDocxArrayBuffer } from './client-docx-meta';
import type {
  BrowseResult,
  DocSummary,
  HostCapabilitiesSummary,
  RecentFileEntry,
  ToolPayload,
  ViewerPreferences,
} from '../types';

interface AntigravitySidecarBridge {
  conversationId?: string | null;
  fetch: (url: string, options?: RequestInit) => Promise<Response>;
  getWorkspaceUris?: () => Promise<string[]>;
  onWorkspaceChange?: (listener: (uris: string[]) => void) => () => void;
  agent?: {
    sendMessage: (message: string, convId?: string) => Promise<unknown>;
  };
    ui?: {
      setTabTitle?: (title: string | null) => void;
      addArtifactComment?: (params: {
        id?: string;
        uri: string;
        comment: string;
        selection?: string;
        pageTitle?: string;
        sidecarViewLink?: string;
        fallbackConversationId?: string;
      }) => void;
    };
}

declare global {
  interface Window {
    sidecar?: AntigravitySidecarBridge;
    __ANTIGRAVITY_SIDECAR_CONFIG__?: Record<string, unknown>;
    __ANTIGRAVITY_SIDECAR_SEARCH__?: string;
  }
}

export function getSidecarSearchString(): string {
  if (typeof window === 'undefined') return '';
  const injected = window.__ANTIGRAVITY_SIDECAR_SEARCH__;
  if (typeof injected === 'string' && injected.trim()) {
    return injected.startsWith('?') ? injected : `?${injected}`;
  }
  return window.location.search || '';
}

export interface McpClientCallbacks {
  onToolInput?: (args: Record<string, unknown>) => void;
  onToolResult?: (payload: ToolPayload) => void;
  onThemeChange?: (theme: 'light' | 'dark') => void;
}

export class WordViewerMcpClient {
  readonly app: App;
  readonly isSidecar: boolean;
  connected = false;
  workspaceUris: string[] = [];
  capabilities: HostCapabilitiesSummary = {
    serverTools: false,
    message: false,
    updateModelContext: false,
  };

  constructor(callbacks: McpClientCallbacks) {
    this.isSidecar = Boolean(
      typeof window !== 'undefined' &&
        (window.sidecar || window.__ANTIGRAVITY_SIDECAR_CONFIG__)
    );
    this.app = new App({ name: 'Word Viewer', version: '1.0.0' }, {});

    if (!this.isSidecar) {
      // Register all handlers BEFORE connect() so no initial notification is missed
      this.app.ontoolinput = (params) => {
        if (params?.arguments && callbacks.onToolInput) {
          callbacks.onToolInput(params.arguments as Record<string, unknown>);
        }
      };

      this.app.ontoolresult = (result) => {
        if (callbacks.onToolResult && result?.structuredContent) {
          callbacks.onToolResult(result.structuredContent as unknown as ToolPayload);
        }
      };

      this.app.onhostcontextchanged = (ctx) => {
        if (ctx?.theme) {
          applyDocumentTheme(ctx.theme);
          if (callbacks.onThemeChange) {
            callbacks.onThemeChange(ctx.theme === 'dark' ? 'dark' : 'light');
          }
        }
        if (ctx?.styles?.variables) {
          applyHostStyleVariables(ctx.styles.variables);
        }
      };
    }
  }

  private sidecarFetch(url: string, options?: RequestInit): Promise<Response> {
    if (typeof window !== 'undefined' && window.sidecar?.fetch) {
      return window.sidecar.fetch(url, options);
    }
    return fetch(url, options);
  }

  private getWorkspaceQueryParam(): string {
    if (!this.workspaceUris.length) return '';
    return this.workspaceUris.join('\n');
  }

  async connect(): Promise<{
    connected: boolean;
    isSidecar: boolean;
    theme: 'light' | 'dark';
    capabilities: HostCapabilitiesSummary;
  }> {
    let theme: 'light' | 'dark' = 'light';

    if (this.isSidecar) {
      this.connected = true;
      const sc = window.sidecar;
      const hasConv = Boolean(sc?.conversationId);
      this.capabilities = {
        serverTools: true,
        message: Boolean(sc?.agent?.sendMessage && hasConv),
        // Antigravity's composer context pill is powered by MCP App `updateModelContext`;
        // Sidecar mode uses formatted citation copy instead of a silent no-op button.
        updateModelContext: false,
      };

      if (sc?.getWorkspaceUris) {
        try {
          const uris = await Promise.race([
            sc.getWorkspaceUris(),
            new Promise<string[]>((resolve) => window.setTimeout(() => resolve([]), 500)),
          ]);
          if (Array.isArray(uris)) this.workspaceUris = uris;
        } catch {
          // ignore
        }
      }
      sc?.onWorkspaceChange?.((uris) => {
        if (Array.isArray(uris)) this.workspaceUris = uris;
      });

      const prefersDark =
        typeof window !== 'undefined' &&
        window.matchMedia?.('(prefers-color-scheme: dark)').matches;
      theme = prefersDark ? 'dark' : 'light';
      document.documentElement.setAttribute('data-theme', theme);
      return {
        connected: true,
        isSidecar: true,
        theme,
        capabilities: this.capabilities,
      };
    }

    try {
      await this.app.connect();
      this.connected = true;

      const ctx = this.app.getHostContext();
      if (ctx?.theme) {
        applyDocumentTheme(ctx.theme);
        theme = ctx.theme === 'dark' ? 'dark' : 'light';
      }
      if (ctx?.styles?.variables) {
        applyHostStyleVariables(ctx.styles.variables);
      }

      const caps = this.app.getHostCapabilities();
      this.capabilities = {
        serverTools: Boolean(caps?.serverTools),
        message: Boolean(caps?.message),
        updateModelContext: Boolean(caps?.updateModelContext),
      };
    } catch {
      this.connected = false;
      const prefersDark =
        typeof window !== 'undefined' &&
        window.matchMedia?.('(prefers-color-scheme: dark)').matches;
      theme = prefersDark ? 'dark' : 'light';
    }
    return {
      connected: this.connected,
      isSidecar: false,
      theme,
      capabilities: this.capabilities,
    };
  }

  setTabTitle(title: string | null): void {
    if (this.isSidecar && window.sidecar?.ui?.setTabTitle) {
      try {
        window.sidecar.ui.setTabTitle(title);
      } catch {
        // ignore
      }
    }
  }

  private async fetchSidecarJson<T>(url: string, options?: RequestInit): Promise<T> {
    const resp = await this.sidecarFetch(url, { cache: 'no-store', ...options });
    const data = (await resp.json()) as Record<string, unknown>;
    if (!resp.ok || data.ok === false) {
      throw new Error(typeof data.error === 'string' ? data.error : `HTTP ${resp.status}`);
    }
    return data as T;
  }

  private async callTool<T>(name: string, args: Record<string, unknown> = {}): Promise<T> {
    if (!this.connected) {
      throw new Error('当前未连接到 Antigravity 服务，请使用拖拽上传查看文档');
    }
    const res = await this.app.callServerTool({
      name,
      arguments: args,
    });
    const sc = (res?.structuredContent ?? {}) as Record<string, unknown>;
    if (res?.isError || sc.ok === false) {
      const errMsg =
        typeof sc.error === 'string'
          ? sc.error
          : res?.content?.find((c): c is { type: 'text'; text: string } => c.type === 'text')
              ?.text || `Tool ${name} failed`;
      throw new Error(errMsg);
    }
    return sc as T;
  }

  async listHome(): Promise<ToolPayload> {
    if (this.isSidecar) {
      const q = new URLSearchParams();
      const ws = this.getWorkspaceQueryParam();
      if (ws) q.set('workspaces', ws);
      const suffix = q.toString() ? `?${q.toString()}` : '';
      return this.fetchSidecarJson<ToolPayload>(`/api/home${suffix}`);
    }
    return this.callTool<ToolPayload>('app_list_home', {});
  }

  async loadCompleteLocalFile(
    filePath: string,
    onProgress?: (loaded: number, total: number) => void
  ): Promise<{
    document: DocSummary;
    buffer: ArrayBuffer;
    recentFiles?: RecentFileEntry[];
  }> {
    if (this.isSidecar) {
      const resp = await this.sidecarFetch(
        `/api/file?path=${encodeURIComponent(filePath)}`,
        { cache: 'no-store' }
      );
      if (!resp.ok) {
        let msg = `无法读取文件 (HTTP ${resp.status})`;
        try {
          const errJson = (await resp.json()) as { error?: string };
          if (errJson.error) msg = errJson.error;
        } catch {
          // ignore
        }
        throw new Error(msg);
      }

      const resolvedPath = resp.headers.get('X-Word-File-Path')
        ? decodeURIComponent(resp.headers.get('X-Word-File-Path')!)
        : filePath;
      const fileName = resp.headers.get('X-Word-File-Name')
        ? decodeURIComponent(resp.headers.get('X-Word-File-Name')!)
        : resolvedPath.split(/[\\/]/).pop() || resolvedPath;
      const fingerprint = resp.headers.get('X-Word-Fingerprint') || undefined;
      const mtimeMs = Number(resp.headers.get('X-Word-Mtime')) || Date.now();
      const sizeBytes = Number(resp.headers.get('X-Word-Size')) || undefined;

      const buffer = await resp.arrayBuffer();
      onProgress?.(buffer.byteLength, buffer.byteLength);

      const document = await parseDocxArrayBuffer(buffer.slice(0), {
        filePath: resolvedPath,
        fileName,
        sizeBytes: sizeBytes ?? buffer.byteLength,
        mtimeMs,
        fingerprint,
        source: 'local',
      });

      let recentFiles: RecentFileEntry[] | undefined;
      try {
        const home = await this.listHome();
        recentFiles = home.recentFiles;
      } catch {
        // non-fatal
      }

      return { document, buffer, recentFiles };
    }

    const opened = await this.callTool<{
      document: DocSummary;
      recentFiles: RecentFileEntry[];
    }>('app_open_file', { filePath });

    const { buffer, fingerprint } = await this.readDocxArrayBuffer(
      opened.document.filePath,
      onProgress
    );

    return {
      document: {
        ...opened.document,
        fingerprint,
        source: 'local',
      },
      buffer,
      recentFiles: opened.recentFiles,
    };
  }

  async readDocxArrayBuffer(
    filePath: string,
    onProgress?: (loaded: number, total: number) => void
  ): Promise<{ buffer: ArrayBuffer; fingerprint: string }> {
    if (this.isSidecar) {
      const res = await this.loadCompleteLocalFile(filePath, onProgress);
      return { buffer: res.buffer, fingerprint: res.document.fingerprint };
    }

    const chunkSize = 512 * 1024;
    let offset = 0;
    let totalBytes = 0;
    let fingerprint = '';
    const byteChunks: Uint8Array[] = [];

    while (true) {
      const res = await this.callTool<{
        chunkBase64: string;
        offset: number;
        bytesRead: number;
        totalBytes: number;
        done: boolean;
        fingerprint: string;
      }>('app_read_docx_chunk', { filePath, offset, chunkSize });

      totalBytes = res.totalBytes;
      fingerprint = res.fingerprint;

      if (res.chunkBase64) {
        const binary = atob(res.chunkBase64);
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) {
          bytes[i] = binary.charCodeAt(i);
        }
        byteChunks.push(bytes);
      }

      offset += res.bytesRead;
      onProgress?.(offset, totalBytes);

      if (res.done || res.bytesRead === 0) break;
    }

    const combined = new Uint8Array(offset);
    let pos = 0;
    for (const chunk of byteChunks) {
      combined.set(chunk, pos);
      pos += chunk.length;
    }
    return { buffer: combined.buffer, fingerprint };
  }

  async checkFileStatus(
    filePath: string,
    lastFingerprint?: string
  ): Promise<{
    exists: boolean;
    changed: boolean;
    mtimeMs?: number;
    sizeBytes?: number;
    fingerprint?: string;
  }> {
    if (this.isSidecar) {
      const q = new URLSearchParams({ path: filePath });
      if (lastFingerprint) q.set('fingerprint', lastFingerprint);
      const resp = await this.sidecarFetch(`/api/status?${q.toString()}`, {
        cache: 'no-store',
      });
      return (await resp.json()) as {
        exists: boolean;
        changed: boolean;
        mtimeMs?: number;
        sizeBytes?: number;
        fingerprint?: string;
      };
    }
    return this.callTool('app_check_file_status', { filePath, lastFingerprint });
  }

  async browseDirectory(dirPath?: string): Promise<BrowseResult> {
    if (this.isSidecar) {
      const q = new URLSearchParams();
      if (dirPath) q.set('dir', dirPath);
      const ws = this.getWorkspaceQueryParam();
      if (ws) q.set('workspaces', ws);
      const suffix = q.toString() ? `?${q.toString()}` : '';
      return this.fetchSidecarJson<BrowseResult>(`/api/browse${suffix}`);
    }
    return this.callTool('app_browse_directory', dirPath ? { dirPath } : {});
  }

  async createDirectory(
    parentDir: string,
    folderName: string
  ): Promise<{ ok: boolean; createdPath: string }> {
    if (this.isSidecar) {
      return this.fetchSidecarJson('/api/mkdir', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ parentDir, folderName }),
      });
    }
    return this.callTool('app_create_directory', { parentDir, folderName });
  }

  async savePreferences(patch: Partial<ViewerPreferences>): Promise<{
    preferences: ViewerPreferences;
  }> {
    if (this.isSidecar) {
      const q = new URLSearchParams();
      if (patch.viewMode) q.set('viewMode', patch.viewMode);
      if (typeof patch.zoom === 'number') q.set('zoom', String(patch.zoom));
      if (typeof patch.liveWatch === 'boolean') q.set('liveWatch', String(patch.liveWatch));
      if (typeof patch.showSidePanel === 'boolean') {
        q.set('showSidePanel', String(patch.showSidePanel));
      }
      return this.fetchSidecarJson(`/api/prefs?${q.toString()}`);
    }
    return this.callTool('app_save_preferences', patch);
  }

  async exportDocument(params: {
    filePath?: string;
    fileName?: string;
    uploadedBase64?: string;
    htmlContent?: string;
    format: 'docx_copy' | 'md' | 'html' | 'pdf';
    outputPath?: string;
  }): Promise<{
    ok: boolean;
    outputPath?: string;
    engine?: string;
    fallback?: 'print';
    error?: string;
  }> {
    if (this.isSidecar) {
      const resp = await this.sidecarFetch('/api/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ...params,
          workspaces: this.getWorkspaceQueryParam(),
        }),
      });
      return (await resp.json()) as {
        ok: boolean;
        outputPath?: string;
        engine?: string;
        fallback?: 'print';
        error?: string;
      };
    }
    if (!this.connected) {
      throw new Error('当前未连接到 Antigravity 服务');
    }
    const res = await this.app.callServerTool({
      name: 'app_export_document',
      arguments: params,
    });
    return ((res?.structuredContent ?? { ok: false }) as unknown) as {
      ok: boolean;
      outputPath?: string;
      engine?: string;
      fallback?: 'print';
      error?: string;
    };
  }

  async exportReviewReport(params: {
    filePath?: string;
    fileName?: string;
    uploadedBase64?: string;
    format: 'docx' | 'md';
    outputPath?: string;
  }): Promise<{ ok: boolean; outputPath?: string; format?: string; error?: string }> {
    if (this.isSidecar) {
      return this.fetchSidecarJson('/api/export-review', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ...params,
          workspaces: this.getWorkspaceQueryParam(),
        }),
      });
    }
    return this.callTool('app_export_review_report', params);
  }

  async markdownToDocx(params: {
    markdown: string;
    outputPath?: string;
    title?: string;
    author?: string;
    preset?: 'academic' | 'business' | 'minimal';
  }): Promise<{ ok: boolean; outputPath: string; document?: DocSummary; recentFiles?: RecentFileEntry[] }> {
    if (this.isSidecar) {
      return this.fetchSidecarJson('/api/md-to-docx', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ...params,
          workspaces: this.getWorkspaceQueryParam(),
        }),
      });
    }
    return this.callTool('app_markdown_to_docx', params);
  }

  async attachContextToNextMessage(
    label: string,
    contentText: string,
    meta?: { filePath?: string; fileName?: string; selection?: string }
  ): Promise<void> {
    if (this.isSidecar && window.sidecar?.ui?.addArtifactComment) {
      const rawPath = (meta?.filePath || '').replace(/\\/g, '/');
      const encodedPath = rawPath
        ? rawPath
            .replace(/^\/+/, '')
            .split('/')
            .map((seg, idx) =>
              idx === 0 && /^[A-Za-z]:$/.test(seg) ? seg : encodeURIComponent(seg)
            )
            .join('/')
        : '';
      const uri = encodedPath
        ? `file:///${encodedPath}`
        : 'sidecar://word-viewer/viewer/';
      const sidecarLink = rawPath
        ? `sidecar://word-viewer/viewer/?file=${encodeURIComponent(rawPath)}`
        : undefined;
      const convId = window.sidecar.conversationId || undefined;
      window.sidecar.ui.addArtifactComment({
        id: `wv-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        uri,
        comment: `引用自《${meta?.fileName || label}》`,
        selection: meta?.selection || contentText,
        pageTitle: meta?.fileName || label,
        sidecarViewLink: sidecarLink,
        ...(convId ? { fallbackConversationId: convId } : {}),
      });
      return;
    }

    if (!this.connected || !this.capabilities.updateModelContext) {
      throw new Error('当前视图不支持附加上下文到对话');
    }
    await this.app.updateModelContext({
      content: [
        {
          type: 'text',
          text: contentText,
          _meta: {
            'com.google.antigravity/ui': {
              label,
            },
          },
        } as unknown as { type: 'text'; text: string },
      ],
    });
  }

  async sendMessageToConversation(text: string): Promise<void> {
    if (this.isSidecar && window.sidecar?.agent?.sendMessage) {
      await window.sidecar.agent.sendMessage(text);
      return;
    }
    if (!this.connected || !this.capabilities.message) {
      throw new Error('当前视图不支持发送对话消息');
    }
    await this.app.sendMessage({
      role: 'user',
      content: [{ type: 'text', text }],
    });
  }
}
