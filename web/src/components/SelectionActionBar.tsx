import React, { useState } from 'react';
import { Sparkles, Paperclip, Copy, Check, X } from 'lucide-react';
import type { HostCapabilitiesSummary } from '../types';

interface SelectionActionBarProps {
  selectedText: string;
  fileName: string;
  filePath: string;
  capabilities: HostCapabilitiesSummary;
  onAttachContext: (text: string) => Promise<void>;
  onSendMessage: (prompt: string) => Promise<void>;
  onDismiss: () => void;
}

export const SelectionActionBar: React.FC<SelectionActionBarProps> = ({
  selectedText,
  fileName,
  capabilities,
  onAttachContext,
  onSendMessage,
  onDismiss,
}) => {
  const [copied, setCopied] = useState(false);
  const [copiedQuote, setCopiedQuote] = useState(false);
  const [attached, setAttached] = useState(false);
  const [busy, setBusy] = useState(false);

  if (!selectedText.trim()) return null;

  const snippet = selectedText.trim();
  const preview = snippet.length > 48 ? `${snippet.slice(0, 48)}…` : snippet;

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(snippet);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1500);
    } catch {
      // Clipboard may be restricted in some sandbox contexts
    }
  };

  const handleCopyQuote = async () => {
    const formatted = `引用自《${fileName}》：\n> ${snippet.replace(/\n/g, '\n> ')}\n`;
    try {
      await navigator.clipboard.writeText(formatted);
      setCopiedQuote(true);
      window.setTimeout(() => setCopiedQuote(false), 1800);
    } catch {
      // ignore
    }
  };

  const handleAttach = async () => {
    setBusy(true);
    try {
      await onAttachContext(snippet);
      setAttached(true);
      window.setTimeout(() => setAttached(false), 2000);
    } finally {
      setBusy(false);
    }
  };

  const handleAsk = async (instruction: string) => {
    setBusy(true);
    try {
      await onSendMessage(
        `${instruction}\n\n来源文档：《${fileName}》\n选定内容：\n> ${snippet.replace(/\n/g, '\n> ')}`
      );
      onDismiss();
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="wv-selection-bar" role="region" aria-label="选中文本操作">
      <div className="wv-selection-preview" title={snippet}>
        已选中 {snippet.length} 字：“{preview}”
      </div>
      <div className="wv-selection-actions">
        {capabilities.updateModelContext ? (
          <button
            type="button"
            className="wv-btn wv-btn-primary"
            disabled={busy}
            onClick={() => void handleAttach()}
            title="将选中段落添加到聊天对话框作为上下文"
          >
            {attached ? <Check size={14} /> : <Paperclip size={14} />}
            <span>{attached ? '已添加' : '添加到对话框'}</span>
          </button>
        ) : (
          <button
            type="button"
            className="wv-btn wv-btn-primary"
            onClick={() => void handleCopyQuote()}
            title="复制带出处的引用片段，可直接 Ctrl+V 粘贴到对话框"
          >
            {copiedQuote ? <Check size={14} /> : <Paperclip size={14} />}
            <span>{copiedQuote ? '已复制引用' : '复制引用'}</span>
          </button>
        )}
        {capabilities.message && (
          <>
            <button
              type="button"
              className="wv-btn"
              disabled={busy}
              onClick={() => void handleAsk('请帮我解读并总结以下 Word 文档选段：')}
            >
              <Sparkles size={14} />
              <span>解读</span>
            </button>
            <button
              type="button"
              className="wv-btn"
              disabled={busy}
              onClick={() => void handleAsk('请帮我润色并优化以下 Word 文档选段的表达：')}
            >
              <span>润色</span>
            </button>
          </>
        )}
        <button type="button" className="wv-btn" onClick={() => void handleCopy()}>
          {copied ? <Check size={14} /> : <Copy size={14} />}
          <span>{copied ? '已复制' : '复制'}</span>
        </button>
        <button type="button" className="wv-icon-btn" onClick={onDismiss} title="关闭">
          <X size={14} />
        </button>
      </div>
    </div>
  );
};
