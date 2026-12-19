import React, { useEffect, useRef, useState } from 'react';
import {
  Upload,
  FolderOpen,
  FileText,
  Clock,
  FolderSearch,
  FilePlus2,
  Download,
  Printer,
  FileCode2,
  ClipboardList,
  CopyPlus,
} from 'lucide-react';
import type { BrowseEntry, RecentFileEntry } from '../types';

export type QuickExportFormat = 'pdf' | 'md' | 'docx_copy' | 'review_docx' | 'review_md';

interface WelcomeDropzoneProps {
  recentFiles: RecentFileEntry[];
  workspaceFiles: BrowseEntry[];
  canUseServer: boolean;
  isExporting: boolean;
  onOpenPath: (filePath: string) => void;
  onOpenBrowser: () => void;
  onTriggerUpload: () => void;
  onOpenMdToDocx: () => void;
  onQuickExportFile: (filePath: string, fileName: string, format: QuickExportFormat) => void;
}

export const WelcomeDropzone: React.FC<WelcomeDropzoneProps> = ({
  recentFiles,
  workspaceFiles,
  canUseServer,
  isExporting,
  onOpenPath,
  onOpenBrowser,
  onTriggerUpload,
  onOpenMdToDocx,
  onQuickExportFile,
}) => {
  const [manualPath, setManualPath] = useState('');
  const [activeMenuKey, setActiveMenuKey] = useState<string | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!activeMenuKey) return;
    const onDocClick = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setActiveMenuKey(null);
      }
    };
    document.addEventListener('mousedown', onDocClick);
    return () => document.removeEventListener('mousedown', onDocClick);
  }, [activeMenuKey]);

  const defaultExportTarget = (() => {
    if (manualPath.trim()) {
      const p = manualPath.trim();
      return { filePath: p, fileName: p.split(/[\\/]/).pop() || p };
    }
    if (recentFiles[0]) {
      return { filePath: recentFiles[0].filePath, fileName: recentFiles[0].fileName };
    }
    if (workspaceFiles[0]) {
      return { filePath: workspaceFiles[0].path, fileName: workspaceFiles[0].name };
    }
    return null;
  })();

  const renderExportMenu = (filePath: string, fileName: string) => (
    <div
      className="wv-dropdown-menu wv-home-export-menu"
      role="menu"
      onClick={(e) => e.stopPropagation()}
    >
      <div className="wv-menu-group" title={fileName}>
        导出：{fileName}
      </div>
      <button
        type="button"
        className="wv-menu-item"
        onClick={() => {
          setActiveMenuKey(null);
          onQuickExportFile(filePath, fileName, 'pdf');
        }}
      >
        <Printer size={14} />
        <span>导出为 PDF</span>
      </button>
      <button
        type="button"
        className="wv-menu-item"
        onClick={() => {
          setActiveMenuKey(null);
          onQuickExportFile(filePath, fileName, 'md');
        }}
      >
        <FileCode2 size={14} />
        <span>导出为 Markdown (.md)</span>
      </button>
      <button
        type="button"
        className="wv-menu-item"
        onClick={() => {
          setActiveMenuKey(null);
          onQuickExportFile(filePath, fileName, 'docx_copy');
        }}
      >
        <CopyPlus size={14} />
        <span>另存为 .docx 副本</span>
      </button>
      <div className="wv-menu-sep" />
      <button
        type="button"
        className="wv-menu-item"
        onClick={() => {
          setActiveMenuKey(null);
          onQuickExportFile(filePath, fileName, 'review_docx');
        }}
      >
        <ClipboardList size={14} />
        <span>导出审阅报告 (Word .docx)</span>
      </button>
      <button
        type="button"
        className="wv-menu-item"
        onClick={() => {
          setActiveMenuKey(null);
          onQuickExportFile(filePath, fileName, 'review_md');
        }}
      >
        <ClipboardList size={14} />
        <span>导出审阅报告 (Markdown .md)</span>
      </button>
    </div>
  );

  return (
    <div className="wv-welcome" ref={rootRef}>
      <div className="wv-welcome-hero">
        <div className="wv-welcome-icon">
          <FileText size={32} />
        </div>
        <h1>Word Viewer</h1>
        <p>
          在 Antigravity 内直接查看、生成与导出 Microsoft Word（<code>.docx</code>）文档，支持高保真排版、学术公式与三线表、Markdown 转 Word、多格式导出、实时热刷新与划词联动 AI。
        </p>

        <div className="wv-drop-card" onClick={onTriggerUpload}>
          <Upload size={22} />
          <div className="wv-drop-title">拖拽任意 .docx 文件到这里，或点击选择上传</div>
          <div className="wv-drop-sub">支持本地零依赖即时渲染，也可浏览电脑任意路径开启实时预览</div>
        </div>

        {canUseServer && (
          <div className="wv-open-local-box">
            <form
              className="wv-welcome-form"
              onSubmit={(e) => {
                e.preventDefault();
                if (manualPath.trim()) onOpenPath(manualPath.trim());
              }}
            >
              <input
                type="text"
                value={manualPath}
                onChange={(e) => setManualPath(e.target.value)}
                placeholder="输入本机 .docx 绝对路径，如 F:\Project\paper.docx"
              />
              <button type="submit" className="wv-btn wv-btn-primary">
                打开路径
              </button>
              <button type="button" className="wv-btn" onClick={onOpenBrowser}>
                <FolderOpen size={15} />
                <span>浏览电脑</span>
              </button>
              <button type="button" className="wv-btn" onClick={onOpenMdToDocx}>
                <FilePlus2 size={15} />
                <span>Markdown 转 Word</span>
              </button>
              <div className="wv-dropdown">
                <button
                  type="button"
                  className={`wv-btn ${activeMenuKey === '__hero__' ? 'is-active' : ''}`}
                  disabled={isExporting || !defaultExportTarget}
                  title={
                    defaultExportTarget
                      ? `快捷导出：${defaultExportTarget.fileName}`
                      : '先打开或输入一个 .docx 路径即可快捷导出'
                  }
                  onClick={() =>
                    setActiveMenuKey((prev) => (prev === '__hero__' ? null : '__hero__'))
                  }
                >
                  <Download size={15} />
                  <span>{isExporting ? '导出中...' : '快捷导出'}</span>
                </button>
                {activeMenuKey === '__hero__' &&
                  defaultExportTarget &&
                  renderExportMenu(
                    defaultExportTarget.filePath,
                    defaultExportTarget.fileName
                  )}
              </div>
            </form>
          </div>
        )}
      </div>

      <div className="wv-welcome-columns">
        {recentFiles.length > 0 && (
          <section
            className={`wv-welcome-card ${activeMenuKey?.startsWith('recent:') ? 'has-open-menu' : ''}`}
          >
            <h2>
              <Clock size={15} />
              <span>最近打开</span>
            </h2>
            <ul className="wv-welcome-list">
              {recentFiles.slice(0, 8).map((f) => {
                const menuKey = `recent:${f.filePath}`;
                const isOpen = activeMenuKey === menuKey;
                return (
                  <li key={f.filePath} className={`wv-wl-row ${isOpen ? 'has-open-menu' : ''}`}>
                    <button
                      type="button"
                      className="wv-wl-main"
                      onClick={() => onOpenPath(f.filePath)}
                      title={f.filePath}
                    >
                      <FileText size={14} />
                      <div className="wv-wl-text">
                        <span className="wv-wl-name">{f.fileName}</span>
                        <span className="wv-wl-path">{f.filePath}</span>
                      </div>
                    </button>
                    {canUseServer && (
                      <div className="wv-dropdown">
                        <button
                          type="button"
                          className={`wv-wl-export-btn ${activeMenuKey === menuKey ? 'is-active' : ''}`}
                          disabled={isExporting}
                          title={`导出 ${f.fileName}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            setActiveMenuKey((prev) => (prev === menuKey ? null : menuKey));
                          }}
                        >
                          <Download size={14} />
                        </button>
                        {activeMenuKey === menuKey &&
                          renderExportMenu(f.filePath, f.fileName)}
                      </div>
                    )}
                  </li>
                );
              })}
            </ul>
          </section>
        )}

        {workspaceFiles.length > 0 && (
          <section
            className={`wv-welcome-card ${activeMenuKey?.startsWith('ws:') ? 'has-open-menu' : ''}`}
          >
            <h2>
              <FolderSearch size={15} />
              <span>当前工作区中的 Word 文档</span>
            </h2>
            <ul className="wv-welcome-list">
              {workspaceFiles.slice(0, 12).map((f) => {
                const menuKey = `ws:${f.path}`;
                const isOpen = activeMenuKey === menuKey;
                return (
                  <li key={f.path} className={`wv-wl-row ${isOpen ? 'has-open-menu' : ''}`}>
                    <button
                      type="button"
                      className="wv-wl-main"
                      onClick={() => onOpenPath(f.path)}
                      title={f.path}
                    >
                      <FileText size={14} />
                      <div className="wv-wl-text">
                        <span className="wv-wl-name">{f.name}</span>
                        <span className="wv-wl-path">{f.path}</span>
                      </div>
                    </button>
                    {canUseServer && (
                      <div className="wv-dropdown">
                        <button
                          type="button"
                          className={`wv-wl-export-btn ${activeMenuKey === menuKey ? 'is-active' : ''}`}
                          disabled={isExporting}
                          title={`导出 ${f.name}`}
                          onClick={(e) => {
                            e.stopPropagation();
                            setActiveMenuKey((prev) => (prev === menuKey ? null : menuKey));
                          }}
                        >
                          <Download size={14} />
                        </button>
                        {activeMenuKey === menuKey && renderExportMenu(f.path, f.name)}
                      </div>
                    )}
                  </li>
                );
              })}
            </ul>
          </section>
        )}
      </div>
    </div>
  );
};
