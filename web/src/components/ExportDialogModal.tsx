import React, { useEffect, useState } from 'react';
import { Download, FolderOpen, X } from 'lucide-react';
import type { ExportAction } from './TopBar';

export interface PendingExportRequest {
  action: Exclude<ExportAction, 'print_pdf'>;
  filePath?: string;
  fileName: string;
  isUploaded: boolean;
  defaultDir: string;
  defaultFileName: string;
  ext: string;
  label: string;
}

interface ExportDialogModalProps {
  request: PendingExportRequest | null;
  busy: boolean;
  onClose: () => void;
  onPickFolder: (currentDir: string, onPicked: (folder: string) => void) => void;
  onConfirm: (outputPath: string) => Promise<void>;
}

function joinFolderAndFile(folder: string, fileName: string, ext: string): string {
  const f = folder.trim().replace(/[\\/]+$/, '');
  let name = fileName.trim();
  if (!name) name = `export${ext}`;
  if (!name.toLowerCase().endsWith(ext.toLowerCase())) {
    name += ext;
  }
  if (!f) return name;
  const sep = f.includes('\\') || /^[A-Za-z]:/.test(f) ? '\\' : '/';
  return `${f}${sep}${name}`;
}

export const ExportDialogModal: React.FC<ExportDialogModalProps> = ({
  request,
  busy,
  onClose,
  onPickFolder,
  onConfirm,
}) => {
  const [folder, setFolder] = useState('');
  const [fileName, setFileName] = useState('');

  useEffect(() => {
    if (request) {
      setFolder(request.defaultDir);
      setFileName(request.defaultFileName);
    }
  }, [request]);

  if (!request) return null;

  const fullPath = joinFolderAndFile(folder, fileName, request.ext);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    await onConfirm(fullPath);
  };

  return (
    <div className="wv-modal-backdrop" onClick={onClose}>
      <div className="wv-modal wv-modal-sm" onClick={(e) => e.stopPropagation()}>
        <div className="wv-modal-header">
          <div className="wv-modal-title">
            <Download size={16} />
            <span>{request.label} — 选择保存位置</span>
          </div>
          <button type="button" className="wv-icon-btn" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <form className="wv-md-form" onSubmit={(e) => void handleSubmit(e)}>
          <div className="wv-field">
            <span>导出文件夹（支持直接输入新路径，不存在时自动创建）</span>
            <div className="wv-input-with-btn">
              <input
                type="text"
                value={folder}
                onChange={(e) => setFolder(e.target.value)}
                placeholder="留空则保存到默认目录，或点右侧选择/新建文件夹"
              />
              <button
                type="button"
                className="wv-btn"
                onClick={() => onPickFolder(folder, (picked) => setFolder(picked))}
              >
                <FolderOpen size={14} />
                <span>选择 / 新建</span>
              </button>
            </div>
          </div>

          <label className="wv-field">
            <span>导出文件名</span>
            <input
              type="text"
              value={fileName}
              onChange={(e) => setFileName(e.target.value)}
              placeholder={`例如 report${request.ext}`}
              autoFocus
            />
          </label>

          <div className="wv-export-preview-path" title={fullPath}>
            最终保存路径：<code>{fullPath}</code>
          </div>

          <div className="wv-modal-footer">
            <button type="button" className="wv-btn" onClick={onClose} disabled={busy}>
              取消
            </button>
            <button type="submit" className="wv-btn wv-btn-primary" disabled={busy}>
              <Download size={14} />
              <span>{busy ? '正在导出...' : '确认导出'}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
