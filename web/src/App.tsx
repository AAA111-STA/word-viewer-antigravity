import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Upload, AlertCircle, CheckCircle2 } from 'lucide-react';
import { ExportDialogModal, type PendingExportRequest } from './components/ExportDialogModal';
import { FileBrowserModal } from './components/FileBrowserModal';
import { MarkdownToDocxModal } from './components/MarkdownToDocxModal';
import { SelectionActionBar, type SelectionAnchor } from './components/SelectionActionBar';
import { SidePanel } from './components/SidePanel';
import { TopBar, type ExportAction } from './components/TopBar';
import { WelcomeDropzone, type QuickExportFormat } from './components/WelcomeDropzone';
import { parseUploadedDocx } from './lib/client-docx-meta';
import {
  applySearchHighlights,
  clearSearchHighlights,
  renderDocxPageMode,
  renderDocxReflowMode,
  scrollToHeadingInDom,
  setActiveSearchHit,
} from './lib/docx-render';
import { getSidecarSearchString, WordViewerMcpClient } from './lib/mcp-client';
import type {
  BrowseEntry,
  DocSummary,
  HostCapabilitiesSummary,
  RecentFileEntry,
  ToolPayload,
} from './types';

export const App: React.FC = () => {
  const clientRef = useRef<WordViewerMcpClient | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const mainRef = useRef<HTMLElement | null>(null);
  const viewportRef = useRef<HTMLDivElement | null>(null);
  const docBodyRef = useRef<HTMLDivElement | null>(null);
  const docStyleRef = useRef<HTMLDivElement | null>(null);
  const activeBufferRef = useRef<ArrayBuffer | null>(null);
  const renderSeqRef = useRef(0);
  const loadingRef = useRef(false);
  const dragCounterRef = useRef(0);
  const searchHitsRef = useRef<HTMLElement[]>([]);

  const [connected, setConnected] = useState(false);
  const [capabilities, setCapabilities] = useState<HostCapabilitiesSummary>({
    serverTools: false,
    message: false,
    updateModelContext: false,
  });

  const [doc, setDoc] = useState<DocSummary | null>(null);
  const [recentFiles, setRecentFiles] = useState<RecentFileEntry[]>([]);
  const [workspaceFiles, setWorkspaceFiles] = useState<BrowseEntry[]>([]);
  const [viewMode, setViewMode] = useState<'page' | 'reflow'>('page');
  const [zoom, setZoom] = useState(100);
  const [fitWidth, setFitWidth] = useState(true);
  const [effectiveScale, setEffectiveScale] = useState(1);
  const [liveWatch, setLiveWatch] = useState(true);
  const [showSidePanel, setShowSidePanel] = useState(false);
  const [browserOpen, setBrowserOpen] = useState(false);
  const [folderPickerState, setFolderPickerState] = useState<{
    open: boolean;
    initialDir?: string;
    onPicked?: (folder: string) => void;
  }>({ open: false });
  const [pendingExport, setPendingExport] = useState<PendingExportRequest | null>(null);
  const [mdModalOpen, setMdModalOpen] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [exportedDocxPath, setExportedDocxPath] = useState<string | null>(null);

  const [isLoading, setIsLoading] = useState(false);
  const [loadingText, setLoadingText] = useState('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchCount, setSearchCount] = useState(0);
  const [searchActiveIndex, setSearchActiveIndex] = useState(0);

  const [selectedText, setSelectedText] = useState('');
  const [selectionAnchor, setSelectionAnchor] = useState<SelectionAnchor | null>(null);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    window.setTimeout(() => {
      setToast((prev) => (prev === msg ? null : prev));
    }, 2600);
  }, []);

  const recomputeScale = useCallback(() => {
    if (viewMode !== 'page') {
      setEffectiveScale(zoom / 100);
      return;
    }
    if (!fitWidth) {
      setEffectiveScale(zoom / 100);
      return;
    }
    const viewport = viewportRef.current;
    const body = docBodyRef.current;
    if (!viewport || !body) {
      setEffectiveScale(1);
      return;
    }
    const pageEl = body.querySelector<HTMLElement>('section.wv-docx, .wv-docx-wrapper > section');
    const naturalWidth = pageEl ? pageEl.offsetWidth : 794;
    if (naturalWidth <= 0) {
      setEffectiveScale(1);
      return;
    }
    const available = Math.max(260, viewport.clientWidth - 36);
    const ratio = Math.min(1.15, Math.max(0.35, available / naturalWidth));
    setEffectiveScale(Number(ratio.toFixed(3)));
  }, [fitWidth, viewMode, zoom]);

  const renderBufferIntoDom = useCallback(
    async (
      buffer: ArrayBuffer,
      mode: 'page' | 'reflow',
      options?: {
        preserveScrollRatio?: number;
        targetHeading?: string;
        searchQuery?: string;
      }
    ) => {
      const bodyEl = docBodyRef.current;
      const styleEl = docStyleRef.current;
      if (!bodyEl || !styleEl) return;

      // Pass a fresh slice so libraries cannot detach our cached ArrayBuffer
      const cloned = buffer.slice(0);
      if (mode === 'page') {
        await renderDocxPageMode(cloned, bodyEl, styleEl);
      } else {
        styleEl.innerHTML = '';
        await renderDocxReflowMode(cloned, bodyEl);
      }

      // Compute scale on next frame once layout is settled
      requestAnimationFrame(() => {
        recomputeScale();

        if (options?.searchQuery && options.searchQuery.trim()) {
          const hits = applySearchHighlights(bodyEl, options.searchQuery);
          searchHitsRef.current = hits;
          setSearchCount(hits.length);
          setSearchActiveIndex(0);
          if (hits.length > 0) setActiveSearchHit(hits, 0);
        } else {
          searchHitsRef.current = [];
          setSearchCount(0);
          setSearchActiveIndex(0);
        }

        if (options?.targetHeading) {
          scrollToHeadingInDom(bodyEl, options.targetHeading);
        } else if (
          typeof options?.preserveScrollRatio === 'number' &&
          viewportRef.current
        ) {
          const vp = viewportRef.current;
          const maxScroll = Math.max(0, vp.scrollHeight - vp.clientHeight);
          vp.scrollTop = Math.round(maxScroll * options.preserveScrollRatio);
        } else if (viewportRef.current) {
          viewportRef.current.scrollTop = 0;
        }
      });
    },
    [recomputeScale]
  );

  const loadLocalDocument = useCallback(
    async (
      filePath: string,
      opts?: {
        preloadedDoc?: DocSummary;
        targetHeading?: string;
        searchQuery?: string;
        overrideViewMode?: 'page' | 'reflow';
        preserveScroll?: boolean;
        silentToast?: string;
      }
    ) => {
      const client = clientRef.current;
      if (!client) return;

      const seq = ++renderSeqRef.current;
      loadingRef.current = true;
      setIsLoading(true);
      setErrorMsg(null);
      setLoadingText('正在读取文档元数据...');

      let scrollRatio: number | undefined;
      if (opts?.preserveScroll && viewportRef.current) {
        const vp = viewportRef.current;
        const maxScroll = Math.max(1, vp.scrollHeight - vp.clientHeight);
        scrollRatio = vp.scrollTop / maxScroll;
      }

      try {
        let updatedSummary: DocSummary;
        let buffer: ArrayBuffer;

        if (opts?.preloadedDoc && !client.isSidecar) {
          const summary: DocSummary = { ...opts.preloadedDoc, source: 'local' };
          setDoc(summary);
          setLoadingText('正在加载文档内容...');
          const loaded = await client.readDocxArrayBuffer(
            summary.filePath,
            (doneBytes, total) => {
              if (total > 0) {
                const pct = Math.min(100, Math.round((doneBytes / total) * 100));
                setLoadingText(`正在加载文档内容 (${pct}%)...`);
              }
            }
          );
          if (seq !== renderSeqRef.current) return;
          buffer = loaded.buffer;
          updatedSummary = { ...summary, fingerprint: loaded.fingerprint, source: 'local' };
        } else {
          const loaded = await client.loadCompleteLocalFile(
            filePath,
            (doneBytes, total) => {
              if (total > 0) {
                const pct = Math.min(100, Math.round((doneBytes / total) * 100));
                setLoadingText(`正在加载文档内容 (${pct}%)...`);
              }
            }
          );
          if (seq !== renderSeqRef.current) return;
          buffer = loaded.buffer;
          updatedSummary = loaded.document;
          if (loaded.recentFiles) setRecentFiles(loaded.recentFiles);
        }

        const nextMode = opts?.overrideViewMode ?? viewMode;
        if (opts?.overrideViewMode) {
          setViewMode(opts.overrideViewMode);
        }

        setDoc(updatedSummary);
        client.setTabTitle(updatedSummary.fileName);
        activeBufferRef.current = buffer;

        if (opts?.searchQuery) {
          setSearchOpen(true);
          setSearchQuery(opts.searchQuery);
        }

        setLoadingText('正在渲染 Word 排版...');
        await renderBufferIntoDom(buffer, nextMode, {
          preserveScrollRatio: scrollRatio,
          targetHeading: opts?.targetHeading,
          searchQuery: opts?.searchQuery,
        });

        if (opts?.silentToast) {
          showToast(opts.silentToast);
        }
      } catch (err) {
        if (seq !== renderSeqRef.current) return;
        setErrorMsg(err instanceof Error ? err.message : String(err));
      } finally {
        if (seq === renderSeqRef.current) {
          loadingRef.current = false;
          setIsLoading(false);
          setLoadingText('');
        }
      }
    },
    [renderBufferIntoDom, showToast, viewMode]
  );

  const loadUploadedFile = useCallback(
    async (file: File) => {
      if (!file.name.toLowerCase().endsWith('.docx')) {
        showToast('目前仅支持 .docx 格式的 Word 文档');
        return;
      }
      const seq = ++renderSeqRef.current;
      loadingRef.current = true;
      setIsLoading(true);
      setErrorMsg(null);
      setLoadingText(`正在解析 ${file.name}...`);

      try {
        const buffer = await file.arrayBuffer();
        const summary = await parseUploadedDocx(file, buffer);
        if (seq !== renderSeqRef.current) return;
        setDoc(summary);
        activeBufferRef.current = buffer;
        setLoadingText('正在渲染 Word 排版...');
        await renderBufferIntoDom(buffer, viewMode);
        showToast(`已打开 ${file.name}`);
      } catch (err) {
        if (seq !== renderSeqRef.current) return;
        setErrorMsg(err instanceof Error ? err.message : String(err));
      } finally {
        if (seq === renderSeqRef.current) {
          loadingRef.current = false;
          setIsLoading(false);
          setLoadingText('');
        }
      }
    },
    [renderBufferIntoDom, showToast, viewMode]
  );

  const handleToolPayload = useCallback(
    (payload: ToolPayload) => {
      if (payload.recentFiles) setRecentFiles(payload.recentFiles);
      if (payload.workspaceFiles) setWorkspaceFiles(payload.workspaceFiles);
      if (payload.preferences) {
        setLiveWatch(payload.preferences.liveWatch);
        setZoom(payload.preferences.zoom);
      }

      if (payload.mode === 'error') {
        setErrorMsg(payload.error || '打开 Word 文档失败');
        return;
      }

      if (payload.mode === 'document' && payload.document) {
        const sameFile = doc?.filePath === payload.document.filePath;
        void loadLocalDocument(payload.document.filePath, {
          preloadedDoc: payload.document,
          targetHeading: payload.targetHeading,
          searchQuery: payload.searchQuery,
          overrideViewMode: payload.viewMode,
          preserveScroll: sameFile && Boolean(payload.forceRefresh),
          silentToast:
            sameFile && payload.forceRefresh ? '文档已刷新至最新版本' : undefined,
        });
      }
    },
    [doc?.filePath, loadLocalDocument]
  );

  // Keep latest handleToolPayload in ref so MCP callbacks never see stale closures
  const handleToolPayloadRef = useRef(handleToolPayload);
  handleToolPayloadRef.current = handleToolPayload;

  // Connect to Antigravity MCP App host once on mount
  useEffect(() => {
    const client = new WordViewerMcpClient({
      onToolInput: (args) => {
        if (typeof args.filePath === 'string' && args.filePath.trim()) {
          setIsLoading(true);
          setLoadingText(`正在打开 ${args.filePath}...`);
        }
      },
      onToolResult: (payload) => {
        handleToolPayloadRef.current(payload);
      },
    });
    clientRef.current = client;

    void (async () => {
      const info = await client.connect();
      setConnected(info.connected);
      setCapabilities(info.capabilities);

      // Show side panel by default only when viewport is wide enough (>= 820px)
      if (window.innerWidth >= 820) {
        setShowSidePanel(true);
      }

      if (info.connected && info.capabilities.serverTools) {
        try {
          const home = await client.listHome();
          if (home.recentFiles) setRecentFiles(home.recentFiles);
          if (home.workspaceFiles) setWorkspaceFiles(home.workspaceFiles);
          if (home.preferences) {
            setLiveWatch(home.preferences.liveWatch);
            setZoom(home.preferences.zoom);
          }
        } catch {
          // Non-fatal: tool result may arrive shortly
        }

        // In sidecar mode (e.g. clicked `sidecar://word-viewer/viewer/?file=...`),
        // automatically open the document specified in __ANTIGRAVITY_SIDECAR_SEARCH__ or URL search!
        if (info.isSidecar) {
          const params = new URLSearchParams(getSidecarSearchString());
          const urlFile = params.get('file') || params.get('path');
          const urlHeading = params.get('heading') || undefined;
          const urlSearch = params.get('q') || undefined;
          const urlMode = params.get('mode');
          if (urlFile && urlFile.trim()) {
            void loadLocalDocument(urlFile.trim(), {
              targetHeading: urlHeading,
              searchQuery: urlSearch,
              overrideViewMode:
                urlMode === 'page' || urlMode === 'reflow' ? urlMode : undefined,
            });
          }
        }
      }
    })();
  }, []);

  // Watch for URL query changes when user clicks another `sidecar://word-viewer/viewer/?file=...` pill
  useEffect(() => {
    let lastSearch = getSidecarSearchString();
    const syncFromUrl = () => {
      if (!clientRef.current?.isSidecar) return;
      const currentSearch = getSidecarSearchString();
      if (currentSearch === lastSearch) return;
      lastSearch = currentSearch;
      const params = new URLSearchParams(currentSearch);
      const urlFile = params.get('file') || params.get('path');
      const urlHeading = params.get('heading') || undefined;
      const urlSearch = params.get('q') || undefined;
      const urlMode = params.get('mode');
      if (urlFile && urlFile.trim()) {
        void loadLocalDocument(urlFile.trim(), {
          targetHeading: urlHeading,
          searchQuery: urlSearch,
          overrideViewMode:
            urlMode === 'page' || urlMode === 'reflow' ? urlMode : undefined,
        });
      }
    };
    window.addEventListener('popstate', syncFromUrl);
    const id = window.setInterval(syncFromUrl, 350);
    return () => {
      window.removeEventListener('popstate', syncFromUrl);
      window.clearInterval(id);
    };
  }, [loadLocalDocument]);

  // Re-render when switching between page / reflow mode
  const prevViewModeRef = useRef(viewMode);
  useEffect(() => {
    if (prevViewModeRef.current === viewMode) return;
    prevViewModeRef.current = viewMode;
    if (activeBufferRef.current) {
      void renderBufferIntoDom(activeBufferRef.current, viewMode, {
        searchQuery: searchOpen ? searchQuery : undefined,
      });
    }
    if (connected && capabilities.serverTools) {
      void clientRef.current?.savePreferences({ viewMode }).catch(() => {});
    }
  }, [viewMode, renderBufferIntoDom, searchOpen, searchQuery, connected, capabilities.serverTools]);

  // Recompute fit-to-width on container resize or zoom changes
  useEffect(() => {
    recomputeScale();
    const vp = viewportRef.current;
    if (!vp) return;
    const ro = new ResizeObserver(() => recomputeScale());
    ro.observe(vp);
    return () => ro.disconnect();
  }, [recomputeScale, showSidePanel]);

  // Live auto-reload polling for local files (pairs seamlessly with external Word edits!)
  useEffect(() => {
    if (!connected || !capabilities.serverTools || !liveWatch || !doc || doc.source === 'uploaded') {
      return;
    }

    const timer = window.setInterval(async () => {
      if (loadingRef.current || !clientRef.current) return;
      try {
        const status = await clientRef.current.checkFileStatus(
          doc.filePath,
          doc.fingerprint
        );
        if (status.exists && status.changed) {
          void loadLocalDocument(doc.filePath, {
            preserveScroll: true,
            silentToast: '检测到文档变更，已自动实时刷新',
          });
        }
      } catch {
        // Ignore transient stat failures during atomic saves
      }
    }, 1500);

    return () => window.clearInterval(timer);
  }, [connected, capabilities.serverTools, liveWatch, doc, loadLocalDocument]);

  // Search highlighting updates
  useEffect(() => {
    const bodyEl = docBodyRef.current;
    if (!bodyEl || !doc) return;
    if (!searchOpen || !searchQuery.trim()) {
      clearSearchHighlights(bodyEl);
      searchHitsRef.current = [];
      setSearchCount(0);
      setSearchActiveIndex(0);
      return;
    }
    const timer = window.setTimeout(() => {
      const hits = applySearchHighlights(bodyEl, searchQuery);
      searchHitsRef.current = hits;
      setSearchCount(hits.length);
      setSearchActiveIndex(0);
      if (hits.length > 0) setActiveSearchHit(hits, 0);
    }, 150);
    return () => window.clearTimeout(timer);
  }, [searchOpen, searchQuery, doc]);

  // Keyboard shortcuts (Ctrl+F for in-doc search)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f' && doc) {
        e.preventDefault();
        setSearchOpen(true);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [doc]);

  // Track text selection inside document body and anchor floating popover right above it
  const updateSelectionPopover = useCallback(() => {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
      setSelectedText('');
      setSelectionAnchor(null);
      return;
    }
    const bodyEl = docBodyRef.current;
    const mainEl = mainRef.current;
    if (!bodyEl || !mainEl || !sel.anchorNode || !bodyEl.contains(sel.anchorNode)) {
      return;
    }
    const text = sel.toString().trim();
    if (text.length < 2) {
      setSelectedText('');
      setSelectionAnchor(null);
      return;
    }
    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    if (rect.width === 0 && rect.height === 0) {
      setSelectedText('');
      setSelectionAnchor(null);
      return;
    }

    const hostRect = mainEl.getBoundingClientRect();
    // Hide if selection scrolled outside visible main area
    if (rect.bottom < hostRect.top || rect.top > hostRect.bottom) {
      setSelectionAnchor(null);
      return;
    }

    const popoverHalfW = 165;
    const rawCenterX = rect.left + rect.width / 2 - hostRect.left;
    const clampedLeft = Math.max(
      12 + popoverHalfW,
      Math.min(hostRect.width - 12 - popoverHalfW, rawCenterX)
    );

    const spaceAbove = rect.top - hostRect.top;
    if (spaceAbove >= 48) {
      setSelectionAnchor({
        left: Math.round(clampedLeft),
        top: Math.round(spaceAbove - 8),
        placement: 'above',
      });
    } else {
      setSelectionAnchor({
        left: Math.round(clampedLeft),
        top: Math.round(rect.bottom - hostRect.top + 8),
        placement: 'below',
      });
    }
    setSelectedText(text);
  }, []);

  useEffect(() => {
    document.addEventListener('selectionchange', updateSelectionPopover);
    const vp = viewportRef.current;
    vp?.addEventListener('scroll', updateSelectionPopover, { passive: true });
    window.addEventListener('resize', updateSelectionPopover);
    return () => {
      document.removeEventListener('selectionchange', updateSelectionPopover);
      vp?.removeEventListener('scroll', updateSelectionPopover);
      window.removeEventListener('resize', updateSelectionPopover);
    };
  }, [updateSelectionPopover, doc]);

  const handleSearchStep = (delta: number) => {
    const hits = searchHitsRef.current;
    if (hits.length === 0) return;
    const next = (searchActiveIndex + delta + hits.length) % hits.length;
    setSearchActiveIndex(next);
    setActiveSearchHit(hits, next);
  };

  const handleJumpHeading = (headingText: string) => {
    if (!docBodyRef.current) return;
    const found = scrollToHeadingInDom(docBodyRef.current, headingText);
    if (!found) {
      showToast('未在当前渲染页面中定位到该标题');
    }
  };

  const handleGoHome = () => {
    setDoc(null);
    clientRef.current?.setTabTitle(null);
    activeBufferRef.current = null;
    setErrorMsg(null);
    setSearchOpen(false);
    setSearchQuery('');
    setSelectedText('');
    if (docBodyRef.current) docBodyRef.current.innerHTML = '';
    if (docStyleRef.current) docStyleRef.current.innerHTML = '';
    if (connected && capabilities.serverTools) {
      void clientRef.current
        ?.listHome()
        .then((home) => {
          if (home.recentFiles) setRecentFiles(home.recentFiles);
          if (home.workspaceFiles) setWorkspaceFiles(home.workspaceFiles);
        })
        .catch(() => {});
    }
  };

  const handleAttachContext = async (excerpt: string) => {
    if (!clientRef.current || !doc) return;
    const label = `${doc.fileName} 选段`;
    const payload = `[Word 文档选段]\n文件: ${doc.filePath}\n内容:\n${excerpt}`;
    await clientRef.current.attachContextToNextMessage(label, payload, {
      filePath: doc.filePath,
      fileName: doc.fileName,
      selection: excerpt,
    });
    showToast('已将选段添加到对话框');
  };

  const handleSendMessage = async (prompt: string) => {
    if (!clientRef.current) return;
    await clientRef.current.sendMessageToConversation(prompt);
    showToast('已发送给 AI');
  };

  const bufferToBase64 = (buf: ArrayBuffer): string => {
    const bytes = new Uint8Array(buf);
    const chunkSize = 0x8000;
    const parts: string[] = [];
    for (let i = 0; i < bytes.length; i += chunkSize) {
      parts.push(String.fromCharCode(...bytes.subarray(i, i + chunkSize)));
    }
    return btoa(parts.join(''));
  };

  const buildStandaloneHtml = (docTitle: string): string => {
    const stylesHtml = docStyleRef.current?.innerHTML ?? '';
    const bodyHtml = docBodyRef.current?.innerHTML ?? '';
    return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${docTitle.replace(/</g, '&lt;')}</title>
  <style>
    body { margin: 0; padding: 24px; background: #eef1f5; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', 'Microsoft YaHei', sans-serif; }
    .wv-docx-wrapper { background: transparent !important; padding: 0 !important; display: flex; flex-direction: column; align-items: center; gap: 16px; }
    .wv-docx-wrapper > section.wv-docx { background: #fff !important; color: #111 !important; box-shadow: 0 2px 12px rgba(0,0,0,0.12) !important; margin: 0 auto !important; }
    .wv-reflow-article { max-width: 820px; margin: 0 auto; background: #fff; color: #1e293b; padding: 40px 48px; line-height: 1.75; border-radius: 6px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }
    .wv-reflow-article table { border-collapse: collapse; width: 100%; margin: 1em 0; }
    .wv-reflow-article th, .wv-reflow-article td { border: 1px solid #cbd5e1; padding: 6px 8px; }
    math { font-family: 'Cambria Math', 'STIX Two Math', 'Times New Roman', serif; font-size: 1.06em; }
    @media print {
      body { background: #fff !important; padding: 0 !important; }
      .wv-docx-wrapper > section.wv-docx, .wv-reflow-article { box-shadow: none !important; margin: 0 !important; padding: 0 !important; }
    }
  </style>
  ${stylesHtml}
</head>
<body>${bodyHtml}</body>
</html>`;
  };

  const openExportDialog = (
    action: ExportAction,
    source: { filePath?: string; fileName: string; isUploaded: boolean }
  ) => {
    if (action === 'print_pdf') {
      window.print();
      return;
    }
    const stem = source.fileName.replace(/\.docx$/i, '');
    const defaultDir =
      source.filePath && !source.filePath.startsWith('[')
        ? source.filePath.replace(/[\\/][^\\/]*$/, '')
        : '';
    const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);

    const metaMap: Record<
      Exclude<ExportAction, 'print_pdf'>,
      { ext: string; defaultFileName: string; label: string }
    > = {
      pdf: { ext: '.pdf', defaultFileName: `${stem}.pdf`, label: '导出为 PDF' },
      docx_copy: {
        ext: '.docx',
        defaultFileName: `${stem}_${stamp}.docx`,
        label: '另存为 .docx 副本',
      },
      md: { ext: '.md', defaultFileName: `${stem}.md`, label: '导出为 Markdown' },
      html: { ext: '.html', defaultFileName: `${stem}.html`, label: '导出为独立离线 HTML' },
      review_docx: {
        ext: '.docx',
        defaultFileName: `${stem}_审阅报告.docx`,
        label: '导出审阅报告 (Word)',
      },
      review_md: {
        ext: '.md',
        defaultFileName: `${stem}_审阅报告.md`,
        label: '导出审阅报告 (Markdown)',
      },
    };
    const m = metaMap[action];
    setPendingExport({
      action,
      filePath: source.filePath,
      fileName: source.fileName,
      isUploaded: source.isUploaded,
      defaultDir,
      defaultFileName: m.defaultFileName,
      ext: m.ext,
      label: m.label,
    });
  };

  const executeConfirmedExport = async (
    req: PendingExportRequest,
    outputPath: string
  ) => {
    const client = clientRef.current;
    if (!client) return;

    setIsExporting(true);
    setExportedDocxPath(null);
    setErrorMsg(null);
    try {
      const uploadedBase64 =
        req.isUploaded && activeBufferRef.current
          ? bufferToBase64(activeBufferRef.current)
          : undefined;

      if (req.action === 'review_docx' || req.action === 'review_md') {
        const fmt = req.action === 'review_docx' ? 'docx' : 'md';
        const res = await client.exportReviewReport({
          filePath: req.isUploaded ? undefined : req.filePath,
          fileName: req.fileName,
          uploadedBase64,
          format: fmt,
          outputPath,
        });
        if (res.outputPath) {
          if (fmt === 'docx') setExportedDocxPath(res.outputPath);
          showToast(`已导出审阅报告：${res.outputPath}`);
        }
        setPendingExport(null);
        return;
      }

      if (req.action === 'html') {
        const htmlContent = buildStandaloneHtml(req.fileName);
        const res = await client.exportDocument({
          filePath: req.isUploaded ? undefined : req.filePath,
          fileName: req.fileName,
          htmlContent,
          format: 'html',
          outputPath,
        });
        if (!res.ok) throw new Error(res.error || 'HTML 导出失败');
        showToast(`已导出离线 HTML：${res.outputPath}`);
        setPendingExport(null);
        return;
      }

      const res = await client.exportDocument({
        filePath: req.isUploaded ? undefined : req.filePath,
        fileName: req.fileName,
        uploadedBase64,
        format: req.action,
        outputPath,
      });

      if (!res.ok) {
        if (req.action === 'pdf' && res.fallback === 'print') {
          setPendingExport(null);
          showToast('未检测到本机 Office/LibreOffice，已自动调起打印另存 PDF');
          if (doc) window.setTimeout(() => window.print(), 250);
          return;
        }
        throw new Error(res.error || '导出失败');
      }

      if (req.action === 'docx_copy' && res.outputPath) {
        setExportedDocxPath(res.outputPath);
        showToast(`已另存 .docx 副本：${res.outputPath}`);
      } else if (req.action === 'md') {
        showToast(`已导出 Markdown：${res.outputPath}`);
      } else if (req.action === 'pdf') {
        showToast(`已导出 PDF (${res.engine || 'Native'})：${res.outputPath}`);
      }
      setPendingExport(null);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
    } finally {
      setIsExporting(false);
    }
  };

  const handleExport = (action: ExportAction) => {
    if (!doc) return;
    openExportDialog(action, {
      filePath: doc.filePath,
      fileName: doc.fileName,
      isUploaded: doc.source === 'uploaded',
    });
  };

  const handleQuickExportFromHome = (
    filePath: string,
    fileName: string,
    format: QuickExportFormat
  ) => {
    openExportDialog(format, {
      filePath,
      fileName,
      isUploaded: false,
    });
  };

  const handleMarkdownToDocx = async (params: {
    markdown: string;
    title?: string;
    outputPath?: string;
    preset: 'academic' | 'business' | 'minimal';
  }) => {
    const client = clientRef.current;
    if (!client) throw new Error('当前未连接到 Antigravity 服务');
    const res = await client.markdownToDocx(params);
    if (res.recentFiles) setRecentFiles(res.recentFiles);
    await loadLocalDocument(res.outputPath, {
      preloadedDoc: res.document,
      silentToast: `已生成并打开 Word：${res.outputPath}`,
    });
  };

  // Global drag-and-drop handlers
  const onDragEnter = (e: React.DragEvent) => {
    e.preventDefault();
    dragCounterRef.current += 1;
    setIsDragging(true);
  };
  const onDragOver = (e: React.DragEvent) => {
    e.preventDefault();
  };
  const onDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
    if (dragCounterRef.current === 0) setIsDragging(false);
  };
  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    dragCounterRef.current = 0;
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void loadUploadedFile(file);
    }
  };

  return (
    <div
      className="wv-shell"
      onDragEnter={onDragEnter}
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
    >
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        style={{ display: 'none' }}
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void loadUploadedFile(file);
          e.target.value = '';
        }}
      />

      <TopBar
        currentPath={doc?.filePath ?? ''}
        isUploaded={doc?.source === 'uploaded'}
        hasDocument={Boolean(doc)}
        showSidePanel={showSidePanel}
        onToggleSidePanel={() => setShowSidePanel((v) => !v)}
        onGoHome={handleGoHome}
        onOpenPath={(p) => void loadLocalDocument(p)}
        onOpenBrowser={() => setBrowserOpen(true)}
        onTriggerUpload={() => fileInputRef.current?.click()}
        onOpenMdToDocx={() => setMdModalOpen(true)}
        onExport={(action) => void handleExport(action)}
        isExporting={isExporting}
        viewMode={viewMode}
        onChangeViewMode={setViewMode}
        zoom={zoom}
        fitWidth={fitWidth}
        onZoomChange={(nextZoom) => {
          setFitWidth(false);
          setZoom(nextZoom);
        }}
        onToggleFitWidth={() => {
          setFitWidth((prev) => {
            if (prev) setZoom(100);
            return !prev;
          });
        }}
        liveWatch={liveWatch}
        onToggleLiveWatch={() => {
          setLiveWatch((prev) => {
            const next = !prev;
            if (connected && capabilities.serverTools) {
              void clientRef.current?.savePreferences({ liveWatch: next }).catch(() => {});
            }
            return next;
          });
        }}
        onManualRefresh={() => {
          if (doc && doc.source !== 'uploaded') {
            void loadLocalDocument(doc.filePath, {
              preserveScroll: true,
              silentToast: '已手动刷新文档',
            });
          }
        }}
        isLoading={isLoading}
        searchOpen={searchOpen}
        onToggleSearch={() => setSearchOpen((v) => !v)}
        searchQuery={searchQuery}
        onSearchQueryChange={setSearchQuery}
        searchCount={searchCount}
        searchActiveIndex={searchActiveIndex}
        onSearchPrev={() => handleSearchStep(-1)}
        onSearchNext={() => handleSearchStep(1)}
        canUseServer={connected && capabilities.serverTools}
      />

      <div className="wv-workspace">
        {showSidePanel && (
          <SidePanel
            doc={doc}
            recentFiles={recentFiles}
            workspaceFiles={workspaceFiles}
            onJumpHeading={handleJumpHeading}
            onOpenFile={(p) => void loadLocalDocument(p)}
            onSendCommentToAi={
              capabilities.message ? (text) => void handleSendMessage(text) : undefined
            }
            onExportReview={(fmt) =>
              void handleExport(fmt === 'docx' ? 'review_docx' : 'review_md')
            }
            canSendToAi={capabilities.message}
            canExport={connected && capabilities.serverTools}
          />
        )}

        <main ref={mainRef} className="wv-main">
          {errorMsg && (
            <div className="wv-error-banner">
              <AlertCircle size={15} />
              <span>{errorMsg}</span>
            </div>
          )}

          {!doc && !isLoading ? (
            <WelcomeDropzone
              recentFiles={recentFiles}
              workspaceFiles={workspaceFiles}
              canUseServer={connected && capabilities.serverTools}
              isExporting={isExporting}
              onOpenPath={(p) => void loadLocalDocument(p)}
              onOpenBrowser={() => setBrowserOpen(true)}
              onTriggerUpload={() => fileInputRef.current?.click()}
              onOpenMdToDocx={() => setMdModalOpen(true)}
              onQuickExportFile={(filePath, fileName, format) =>
                void handleQuickExportFromHome(filePath, fileName, format)
              }
            />
          ) : (
            <div
              ref={viewportRef}
              className={`wv-viewport ${viewMode === 'page' ? 'is-page-mode' : 'is-reflow-mode'}`}
            >
              <div ref={docStyleRef} />
              <div
                className="wv-doc-stage"
                style={
                  viewMode === 'page'
                    ? ({ zoom: effectiveScale } as React.CSSProperties)
                    : ({ fontSize: `${Math.round((zoom / 100) * 15)}px` } as React.CSSProperties)
                }
              >
                <div ref={docBodyRef} className="wv-doc-body" />
              </div>
            </div>
          )}

          {isLoading && (
            <div className="wv-loading-overlay">
              <div className="wv-spinner" />
              <span>{loadingText || '加载中...'}</span>
            </div>
          )}

          {doc && selectedText && selectionAnchor && (
            <SelectionActionBar
              selectedText={selectedText}
              anchor={selectionAnchor}
              fileName={doc.fileName}
              filePath={doc.filePath}
              capabilities={capabilities}
              onAttachContext={handleAttachContext}
              onSendMessage={handleSendMessage}
              onDismiss={() => {
                setSelectedText('');
                setSelectionAnchor(null);
                window.getSelection()?.removeAllRanges();
              }}
            />
          )}
        </main>
      </div>

      {doc && (
        <footer className="wv-statusbar">
          <span className="wv-status-name" title={doc.filePath}>
            {doc.fileName}
          </span>
          <span className="wv-status-sep">·</span>
          <span>{doc.stats.words.toLocaleString()} 词</span>
          <span className="wv-status-sep">·</span>
          <span>{doc.stats.paragraphs} 段</span>
          {doc.comments.length > 0 && (
            <>
              <span className="wv-status-sep">·</span>
              <span>{doc.comments.length} 批注</span>
            </>
          )}
          {doc.revisions.length > 0 && (
            <>
              <span className="wv-status-sep">·</span>
              <span>{doc.revisions.length} 修订</span>
            </>
          )}
          <div className="wv-spacer" />
          {doc.source === 'uploaded' ? (
            <span className="wv-status-pill">本地拖入模式</span>
          ) : liveWatch ? (
            <span className="wv-status-pill is-live">● 实时监听保存中</span>
          ) : (
            <span className="wv-status-pill">手动刷新</span>
          )}
        </footer>
      )}

      {toast && (
        <div className="wv-toast" role="status">
          <CheckCircle2 size={14} />
          <span>{toast}</span>
          {exportedDocxPath && (
            <button
              type="button"
              className="wv-toast-action"
              onClick={() => {
                const target = exportedDocxPath;
                setExportedDocxPath(null);
                void loadLocalDocument(target);
              }}
            >
              立即预览
            </button>
          )}
        </div>
      )}

      {isDragging && (
        <div className="wv-drag-overlay">
          <div className="wv-drag-box">
            <Upload size={36} />
            <div>松开鼠标以打开此 Word（.docx）文档</div>
          </div>
        </div>
      )}

      <FileBrowserModal
        open={browserOpen}
        mode="file"
        onClose={() => setBrowserOpen(false)}
        onSelectFile={(p) => void loadLocalDocument(p)}
        onBrowse={(dir) => {
          if (!clientRef.current) {
            return Promise.reject(new Error('MCP server unavailable'));
          }
          return clientRef.current.browseDirectory(dir);
        }}
      />

      <ExportDialogModal
        request={pendingExport}
        busy={isExporting}
        onClose={() => setPendingExport(null)}
        onPickFolder={(currentDir, onPicked) =>
          setFolderPickerState({ open: true, initialDir: currentDir, onPicked })
        }
        onConfirm={(outputPath) => {
          if (!pendingExport) return Promise.resolve();
          return executeConfirmedExport(pendingExport, outputPath);
        }}
      />

      <MarkdownToDocxModal
        open={mdModalOpen}
        onClose={() => setMdModalOpen(false)}
        onPickFolder={(currentDir, onPicked) =>
          setFolderPickerState({ open: true, initialDir: currentDir, onPicked })
        }
        onSubmit={handleMarkdownToDocx}
      />

      <FileBrowserModal
        open={folderPickerState.open}
        mode="folder"
        initialDir={folderPickerState.initialDir}
        onClose={() => setFolderPickerState({ open: false })}
        onSelectFolder={(folder) => {
          folderPickerState.onPicked?.(folder);
          setFolderPickerState({ open: false });
        }}
        onBrowse={(dir) => {
          if (!clientRef.current) {
            return Promise.reject(new Error('MCP server unavailable'));
          }
          return clientRef.current.browseDirectory(dir);
        }}
        onCreateFolder={(parentDir, folderName) => {
          if (!clientRef.current) {
            return Promise.reject(new Error('MCP server unavailable'));
          }
          return clientRef.current.createDirectory(parentDir, folderName);
        }}
      />
    </div>
  );
};
