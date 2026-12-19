import React, { useState } from 'react';
import { FilePlus2, FolderOpen, X, Sparkles } from 'lucide-react';

interface MarkdownToDocxModalProps {
  open: boolean;
  onClose: () => void;
  onPickFolder?: (currentDir: string, onPicked: (folder: string) => void) => void;
  onSubmit: (params: {
    markdown: string;
    title?: string;
    outputPath?: string;
    preset: 'academic' | 'business' | 'minimal';
  }) => Promise<void>;
}

const SAMPLE_MD = `# 实验结果分析报告

## 1. 方法概述

采用加权融合模型评估预测精度，核心公式如下：

$$
\\mathrm{RMSE} = \\sqrt{\\frac{1}{N} \\sum_{i=1}^{N} (\\hat{y}_i - y_i)^2} \\tag{1}
$$

## 2. 对比结果

| 方案 | RMSE | 决定系数 R² |
| --- | --- | --- |
| 基线模型 | 0.184 | 0.812 |
| **加权融合（本文）** | **0.106** | **0.934** |
`;

export const MarkdownToDocxModal: React.FC<MarkdownToDocxModalProps> = ({
  open,
  onClose,
  onPickFolder,
  onSubmit,
}) => {
  const [title, setTitle] = useState('');
  const [outputPath, setOutputPath] = useState('');
  const [preset, setPreset] = useState<'academic' | 'business' | 'minimal'>('academic');
  const [markdown, setMarkdown] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  if (!open) return null;

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!markdown.trim()) {
      setError('请先输入或粘贴 Markdown 内容');
      return;
    }
    setBusy(true);
    setError(null);
    try {
      await onSubmit({
        markdown,
        title: title.trim() || undefined,
        outputPath: outputPath.trim() || undefined,
        preset,
      });
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="wv-modal-backdrop" onClick={onClose}>
      <div className="wv-modal wv-modal-lg" onClick={(e) => e.stopPropagation()}>
        <div className="wv-modal-header">
          <div className="wv-modal-title">
            <FilePlus2 size={16} />
            <span>Markdown 一键生成 Word（.docx）</span>
          </div>
          <button type="button" className="wv-icon-btn" onClick={onClose}>
            <X size={16} />
          </button>
        </div>

        <form className="wv-md-form" onSubmit={(e) => void handleCreate(e)}>
          <div className="wv-md-row">
            <label className="wv-field">
              <span>文档标题（可选）</span>
              <input
                type="text"
                value={title}
                onChange={(e) => setTitle(e.target.value)}
                placeholder="留空则自动取首行 # 标题"
              />
            </label>
            <label className="wv-field">
              <span>排版风格</span>
              <select
                value={preset}
                onChange={(e) =>
                  setPreset(e.target.value as 'academic' | 'business' | 'minimal')
                }
              >
                <option value="academic">学术论文（标准三线表 + 宋体/Times）</option>
                <option value="business">商务报告（现代蓝灰标题）</option>
                <option value="minimal">极简风格</option>
              </select>
            </label>
          </div>

          <div className="wv-field">
            <span>保存路径（可选，留空默认存到工作区或“文档”目录，支持新建文件夹）</span>
            <div className="wv-input-with-btn">
              <input
                type="text"
                value={outputPath}
                onChange={(e) => setOutputPath(e.target.value)}
                placeholder="如 F:\Project\report.docx"
              />
              {onPickFolder && (
                <button
                  type="button"
                  className="wv-btn"
                  onClick={() => {
                    const curDir = outputPath.includes('\\') || outputPath.includes('/')
                      ? outputPath.replace(/[\\/][^\\/]*$/, '')
                      : '';
                    onPickFolder(curDir, (pickedDir) => {
                      const sep = pickedDir.includes('\\') || /^[A-Za-z]:/.test(pickedDir) ? '\\' : '/';
                      const base = (title.trim() || '新建文档').replace(/[<>:"/\\|?*]/g, '_');
                      setOutputPath(`${pickedDir.replace(/[\\/]+$/, '')}${sep}${base}.docx`);
                    });
                  }}
                >
                  <FolderOpen size={14} />
                  <span>选文件夹</span>
                </button>
              )}
            </div>
          </div>

          <div className="wv-field wv-field-grow">
            <div className="wv-field-head">
              <span>Markdown 正文（支持标题、表格、代码块及 $...$ / $$...$$ LaTeX 公式转 Word 原生公式）</span>
              <button
                type="button"
                className="wv-mini-link"
                onClick={() => setMarkdown(SAMPLE_MD)}
              >
                填入示例
              </button>
            </div>
            <textarea
              className="wv-md-textarea"
              value={markdown}
              onChange={(e) => setMarkdown(e.target.value)}
              placeholder="在此粘贴 Markdown 内容或 AI 回复..."
              rows={11}
            />
          </div>

          {error && <div className="wv-error-banner">{error}</div>}

          <div className="wv-modal-footer">
            <button type="button" className="wv-btn" onClick={onClose} disabled={busy}>
              取消
            </button>
            <button type="submit" className="wv-btn wv-btn-primary" disabled={busy}>
              <Sparkles size={14} />
              <span>{busy ? '正在生成 .docx...' : '生成 Word 并立即预览'}</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
