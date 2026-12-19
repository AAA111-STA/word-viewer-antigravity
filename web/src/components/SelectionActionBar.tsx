import React, { useState } from 'react';
import { Sparkles, Paperclip, Copy, Check, X, Wand2 } from 'lucide-react';
import type { HostCapabilitiesSummary } from '../types';

export interface SelectionAnchor {
  left: number;
  top: number;
  placement: 'above' | 'below';
}

interface SelectionActionBarProps {
  selectedText: string;
  anchor: SelectionAnchor | null;
  fileName: string;
  filePath: string;
  capabilities: HostCapabilitiesSummary;
  onAttachContext: (text: string) => Promise<void>;
  onSendMessage: (prompt: string) => Promise<void>;
  onDismiss: () => void;
}

export const SelectionActionBar: React.FC<SelectionActionBarProps> = ({
  selectedText,
  anchor,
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

  if (!selectedText.trim() || !anchor) return null;

  const snippet = selectedText.trim();

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(snippet);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1400);
    } catch {
      // Clipboard may be restricted in some sandbox contexts
    }
  };

  const handleCopyQuote = async () => {
    const formatted = `引用自《${fileName}》：\n> ${snippet.replace(/\n/g, '\n> ')}\n`;
    try {
      await navigator.clipboard.writeText(formatted);
      setCopiedQuote(true);
      window.setTimeout(() => setCopiedQuote(false), 1600);
    } catch {
      // ignore
    }
  };

  const handleAttach = async () => {
    setBusy(true);
    try {
      await onAttachContext(snippet);
      setAttached(true);
      window.setTimeout(() => setAttached(false), 1800);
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
    <div
      className={`wv-selection-popover is-${anchor.placement}`}
      style={{ left: `${anchor.left}px`, top: `${anchor.top}px` }}
      role="toolbar"
      aria-label="选中文本快捷操作"
      onMouseDown={(e) => {
        // Keep the user's text selection intact while clicking toolbar buttons
        e.preventDefault();
      }}
    >
      {capabilities.updateModelContext ? (
        <button
          type="button"
          className="wv-pop-btn is-primary"
          disabled={busy}
          onClick={() => void handleAttach()}
          title="将选中段落添加到聊天对话框作为上下文"
        >
          {attached ? <Check size={13} /> : <Paperclip size={13} />}
          <span>{attached ? '已添加' : '添加到对话框'}</span>
        </button>
      ) : (
        <button
          type="button"
          className="wv-pop-btn is-primary"
          onClick={() => void handleCopyQuote()}
          title="复制带出处的引用片段，可直接 Ctrl+V 粘贴到对话框"
        >
          {copiedQuote ? <Check size={13} /> : <Paperclip size={13} />}
          <span>{copiedQuote ? '已复制引用' : '复制引用'}</span>
        </button>
      )}

      {capabilities.message && (
        <>
          <button
            type="button"
            className="wv-pop-btn"
            disabled={busy}
            onClick={() => void handleAsk('请帮我解读并总结以下 Word 文档选段：')}
            title="发送给 AI 解读这段内容"
          >
            <Sparkles size={13} />
            <span>解读</span>
          </button>
          <button
            type="button"
            className="wv-pop-btn"
            disabled={busy}
            onClick={() => void handleAsk('请帮我润色并优化以下 Word 文档选段的表达：')}
            title="发送给 AI 润色这段内容"
          >
            <Wand2 size={13} />
            <span>润色</span>
          </button>
        </>
      )}

      <button
        type="button"
        className="wv-pop-btn"
        onClick={() => void handleCopy()}
        title="仅复制选中文字"
      >
        {copied ? <Check size={13} /> : <Copy size={13} />}
        <span>{copied ? '已复制' : '复制'}</span>
      </button>

      <button
        type="button"
        className="wv-pop-close"
        onClick={onDismiss}
        title="关闭"
      >
        <X size={13} />
      </button>
    </div>
  );
};
