import React, { useState } from 'react';
import { Upload, FolderOpen, FileText, Clock, FolderSearch, FilePlus2 } from 'lucide-react';
import type { BrowseEntry, RecentFileEntry } from '../types';

interface WelcomeDropzoneProps {
  recentFiles: RecentFileEntry[];
  workspaceFiles: BrowseEntry[];
  canUseServer: boolean;
  onOpenPath: (filePath: string) => void;
  onOpenBrowser: () => void;
  onTriggerUpload: () => void;
  onOpenMdToDocx: () => void;
}

export const WelcomeDropzone: React.FC<WelcomeDropzoneProps> = ({
  recentFiles,
  workspaceFiles,
  canUseServer,
  onOpenPath,
  onOpenBrowser,
  onTriggerUpload,
  onOpenMdToDocx,
}) => {
  const [manualPath, setManualPath] = useState('');

  return (
    <div className="wv-welcome">
      <div className="wv-welcome-hero">
        <div className="wv-welcome-icon">
          <FileText size={32} />
        </div>
        <h1>Word Viewer</h1>
        <p>
          在 Antigravity 内直接查看 Microsoft Word（<code>.docx</code>）文档，支持高保真排版、目录大纲、批注审阅、编辑实时热刷新与划词联动 AI。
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
              <button
                type="button"
                className="wv-btn"
                onClick={onOpenBrowser}
              >
                <FolderOpen size={15} />
                <span>浏览电脑</span>
              </button>
              <button
                type="button"
                className="wv-btn"
                onClick={onOpenMdToDocx}
              >
                <FilePlus2 size={15} />
                <span>Markdown 转 Word</span>
              </button>
            </form>
          </div>
        )}
      </div>

      <div className="wv-welcome-columns">
        {recentFiles.length > 0 && (
          <section className="wv-welcome-card">
            <h2>
              <Clock size={15} />
              <span>最近打开</span>
            </h2>
            <ul className="wv-welcome-list">
              {recentFiles.slice(0, 8).map((f) => (
                <li key={f.filePath}>
                  <button
                    type="button"
                    onClick={() => onOpenPath(f.filePath)}
                    title={f.filePath}
                  >
                    <FileText size={14} />
                    <div className="wv-wl-text">
                      <span className="wv-wl-name">{f.fileName}</span>
                      <span className="wv-wl-path">{f.filePath}</span>
                    </div>
                  </button>
                </li>
              ))}
            </ul>
          </section>
        )}

        {workspaceFiles.length > 0 && (
          <section className="wv-welcome-card">
            <h2>
              <FolderSearch size={15} />
              <span>当前工作区中的 Word 文档</span>
            </h2>
            <ul className="wv-welcome-list">
              {workspaceFiles.slice(0, 12).map((f) => (
                <li key={f.path}>
                  <button
                    type="button"
                    onClick={() => onOpenPath(f.path)}
                    title={f.path}
                  >
                    <FileText size={14} />
                    <div className="wv-wl-text">
                      <span className="wv-wl-name">{f.name}</span>
                      <span className="wv-wl-path">{f.path}</span>
                    </div>
                  </button>
                </li>
              ))}
            </ul>
          </section>
        )}
      </div>
    </div>
  );
};
