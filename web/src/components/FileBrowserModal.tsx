import React, { useEffect, useState } from 'react';
import {
  Folder,
  FileText,
  ArrowUp,
  X,
  HardDrive,
  Search,
  RefreshCw,
} from 'lucide-react';
import type { BrowseResult } from '../types';

interface FileBrowserModalProps {
  open: boolean;
  onClose: () => void;
  onSelectFile: (filePath: string) => void;
  onBrowse: (dirPath?: string) => Promise<BrowseResult>;
}

function formatSize(bytes?: number): string {
  if (!bytes) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export const FileBrowserModal: React.FC<FileBrowserModalProps> = ({
  open,
  onClose,
  onSelectFile,
  onBrowse,
}) => {
  const [data, setData] = useState<BrowseResult | null>(null);
  const [dirInput, setDirInput] = useState('');
  const [filter, setFilter] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const loadDir = async (dirPath?: string) => {
    setLoading(true);
    setError(null);
    try {
      const res = await onBrowse(dirPath);
      setData(res);
      setDirInput(res.currentPath === '__ROOT__' ? '' : res.currentPath);
      setFilter('');
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (open && !data) {
      void loadDir();
    }
  }, [open]);

  if (!open) return null;

  const filteredEntries = (data?.entries ?? []).filter((e) =>
    filter.trim() ? e.name.toLowerCase().includes(filter.trim().toLowerCase()) : true
  );

  return (
    <div className="wv-modal-backdrop" onClick={onClose}>
      <div className="wv-modal" onClick={(e) => e.stopPropagation()}>
        <div className="wv-modal-header">
          <div className="wv-modal-title">
            <HardDrive size={16} />
            <span>浏览本机 Word 文档（.docx）</span>
          </div>
          <button type="button" className="wv-icon-btn" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        {data?.shortcuts && data.shortcuts.length > 0 && (
          <div className="wv-shortcuts">
            {data.shortcuts.map((sc) => (
              <button
                key={sc.path}
                type="button"
                className={`wv-chip ${data.currentPath === sc.path ? 'is-active' : ''}`}
                onClick={() => void loadDir(sc.path)}
              >
                {sc.label}
              </button>
            ))}
          </div>
        )}

        <div className="wv-browser-bar">
          <button
            type="button"
            className="wv-icon-btn"
            disabled={!data?.parentPath || loading}
            onClick={() => data?.parentPath && void loadDir(data.parentPath)}
            title="返回上一级目录"
          >
            <ArrowUp size={15} />
          </button>
          <form
            className="wv-browser-addr-form"
            onSubmit={(e) => {
              e.preventDefault();
              void loadDir(dirInput.trim() || '__ROOT__');
            }}
          >
            <input
              type="text"
              className="wv-browser-addr"
              value={dirInput}
              onChange={(e) => setDirInput(e.target.value)}
              placeholder="输入任意目录路径（如 F:\Documents）按回车跳转"
            />
          </form>
          <button
            type="button"
            className="wv-icon-btn"
            onClick={() => void loadDir(data?.currentPath)}
            title="刷新当前目录"
          >
            <RefreshCw size={14} className={loading ? 'wv-spin' : ''} />
          </button>
        </div>

        <div className="wv-browser-filter">
          <Search size={13} />
          <input
            type="text"
            value={filter}
            onChange={(e) => setFilter(e.target.value)}
            placeholder="过滤当前目录中的文件夹或 .docx 文件..."
          />
        </div>

        {error && <div className="wv-error-banner">{error}</div>}

        <div className="wv-browser-list">
          {loading && !data ? (
            <div className="wv-empty-hint">正在读取目录...</div>
          ) : filteredEntries.length === 0 ? (
            <div className="wv-empty-hint">当前目录下没有子文件夹或 .docx 文件。</div>
          ) : (
            filteredEntries.map((entry) => (
              <button
                key={entry.path}
                type="button"
                className={`wv-browser-row ${entry.isDocx ? 'is-docx' : ''}`}
                onClick={() => {
                  if (entry.isDirectory) {
                    void loadDir(entry.path);
                  } else if (entry.isDocx) {
                    onSelectFile(entry.path);
                    onClose();
                  }
                }}
              >
                {entry.isDirectory ? (
                  <Folder size={16} className="wv-dir-icon" />
                ) : (
                  <FileText size={16} className="wv-doc-icon" />
                )}
                <span className="wv-browser-name">{entry.name}</span>
                {entry.isDocx && (
                  <span className="wv-browser-size">{formatSize(entry.sizeBytes)}</span>
                )}
              </button>
            ))
          )}
        </div>
      </div>
    </div>
  );
};
