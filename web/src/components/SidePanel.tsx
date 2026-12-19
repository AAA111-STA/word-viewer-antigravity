import React, { useState } from 'react';
import {
  ListTree,
  MessageSquare,
  FolderClock,
  FileText,
  PlusCircle,
  MinusCircle,
  Info,
  Download,
} from 'lucide-react';
import type { BrowseEntry, DocSummary, RecentFileEntry } from '../types';

interface SidePanelProps {
  doc: DocSummary | null;
  recentFiles: RecentFileEntry[];
  workspaceFiles: BrowseEntry[];
  onJumpHeading: (headingText: string) => void;
  onOpenFile: (filePath: string) => void;
  onSendCommentToAi?: (text: string) => void;
  onExportReview?: (format: 'docx' | 'md') => void;
  canSendToAi: boolean;
  canExport: boolean;
}

type TabKey = 'outline' | 'review' | 'files';

function formatBytes(bytes?: number): string {
  if (!bytes) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDate(iso?: string): string {
  if (!iso) return '';
  try {
    return new Date(iso).toLocaleString('zh-CN', {
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return iso;
  }
}

export const SidePanel: React.FC<SidePanelProps> = ({
  doc,
  recentFiles,
  workspaceFiles,
  onJumpHeading,
  onOpenFile,
  onSendCommentToAi,
  onExportReview,
  canSendToAi,
  canExport,
}) => {
  const [tab, setTab] = useState<TabKey>('outline');
  const [outlineFilter, setOutlineFilter] = useState('');

  const reviewCount = (doc?.comments.length ?? 0) + (doc?.revisions.length ?? 0);
  const filteredOutline = (doc?.outline ?? []).filter((item) =>
    outlineFilter.trim()
      ? item.text.toLowerCase().includes(outlineFilter.trim().toLowerCase())
      : true
  );

  return (
    <aside className="wv-sidepanel">
      <div className="wv-side-tabs">
        <button
          type="button"
          className={`wv-side-tab ${tab === 'outline' ? 'is-active' : ''}`}
          onClick={() => setTab('outline')}
        >
          <ListTree size={14} />
          <span>大纲</span>
          {doc && doc.outline.length > 0 && (
            <span className="wv-badge">{doc.outline.length}</span>
          )}
        </button>
        <button
          type="button"
          className={`wv-side-tab ${tab === 'review' ? 'is-active' : ''}`}
          onClick={() => setTab('review')}
        >
          <MessageSquare size={14} />
          <span>审阅</span>
          {reviewCount > 0 && <span className="wv-badge">{reviewCount}</span>}
        </button>
        <button
          type="button"
          className={`wv-side-tab ${tab === 'files' ? 'is-active' : ''}`}
          onClick={() => setTab('files')}
        >
          <FolderClock size={14} />
          <span>文件</span>
        </button>
      </div>

      <div className="wv-side-body">
        {tab === 'outline' && (
          <div className="wv-side-section">
            {doc && doc.outline.length > 5 && (
              <input
                type="text"
                className="wv-filter-input"
                placeholder="筛选标题..."
                value={outlineFilter}
                onChange={(e) => setOutlineFilter(e.target.value)}
              />
            )}
            {!doc ? (
              <div className="wv-empty-hint">打开文档后将在此显示章节大纲。</div>
            ) : filteredOutline.length === 0 ? (
              <div className="wv-empty-hint">
                {doc.outline.length === 0
                  ? '该文档未检测到标准 Word 标题样式（Heading 1~6）。'
                  : '没有匹配的标题。'}
              </div>
            ) : (
              <ul className="wv-outline-list">
                {filteredOutline.map((item) => (
                  <li key={item.id}>
                    <button
                      type="button"
                      className="wv-outline-item"
                      style={{ paddingLeft: `${8 + Math.min(item.level - 1, 5) * 14}px` }}
                      onClick={() => onJumpHeading(item.text)}
                      title={item.text}
                    >
                      <span className="wv-outline-lvl">H{item.level}</span>
                      <span className="wv-outline-text">{item.text}</span>
                    </button>
                  </li>
                ))}
              </ul>
            )}

            {doc && (
              <div className="wv-stats-card">
                <div className="wv-stats-title">
                  <Info size={13} />
                  <span>文档概览</span>
                </div>
                <div className="wv-stats-grid">
                  <div>
                    <span className="wv-stat-label">词数</span>
                    <span className="wv-stat-val">{doc.stats.words.toLocaleString()}</span>
                  </div>
                  <div>
                    <span className="wv-stat-label">字符</span>
                    <span className="wv-stat-val">{doc.stats.characters.toLocaleString()}</span>
                  </div>
                  <div>
                    <span className="wv-stat-label">段落</span>
                    <span className="wv-stat-val">{doc.stats.paragraphs}</span>
                  </div>
                  <div>
                    <span className="wv-stat-label">表格 / 图</span>
                    <span className="wv-stat-val">
                      {doc.stats.tables} / {doc.stats.images}
                    </span>
                  </div>
                </div>
                {(doc.properties.creator || doc.properties.lastModifiedBy) && (
                  <div className="wv-meta-lines">
                    {doc.properties.creator && <div>作者：{doc.properties.creator}</div>}
                    {doc.properties.lastModifiedBy && (
                      <div>最后修改：{doc.properties.lastModifiedBy}</div>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {tab === 'review' && (
          <div className="wv-side-section">
            {doc && canExport && onExportReview && (
              <div className="wv-review-export-bar">
                <button
                  type="button"
                  className="wv-btn"
                  onClick={() => onExportReview('docx')}
                  title="将大纲、批注与修订导出为 Word 审阅报告"
                >
                  <Download size={13} />
                  <span>导出 Word 报告</span>
                </button>
                <button
                  type="button"
                  className="wv-btn"
                  onClick={() => onExportReview('md')}
                  title="将大纲、批注与修订导出为 Markdown"
                >
                  <span>.md</span>
                </button>
              </div>
            )}
            {!doc ? (
              <div className="wv-empty-hint">打开文档后可在此查看批注与修订记录。</div>
            ) : reviewCount === 0 ? (
              <div className="wv-empty-hint">该文档暂无批注或修订记录。</div>
            ) : (
              <>
                {doc.comments.length > 0 && (
                  <div className="wv-review-group">
                    <div className="wv-group-label">批注（{doc.comments.length}）</div>
                    {doc.comments.map((c) => (
                      <div key={c.id} className="wv-review-card">
                        <div className="wv-review-head">
                          <strong>{c.author}</strong>
                          <span>{formatDate(c.date)}</span>
                        </div>
                        <div className="wv-review-text">{c.text}</div>
                        {canSendToAi && onSendCommentToAi && (
                          <button
                            type="button"
                            className="wv-mini-link"
                            onClick={() =>
                              onSendCommentToAi(
                                `请帮我处理文档《${doc.fileName}》中 ${c.author} 的这条批注：\n“${c.text}”`
                              )
                            }
                          >
                            发给 AI 处理
                          </button>
                        )}
                      </div>
                    ))}
                  </div>
                )}

                {doc.revisions.length > 0 && (
                  <div className="wv-review-group">
                    <div className="wv-group-label">修订记录（{doc.revisions.length}）</div>
                    {doc.revisions.map((r) => (
                      <div
                        key={r.id}
                        className={`wv-review-card ${
                          r.type === 'insert' ? 'is-ins' : 'is-del'
                        }`}
                      >
                        <div className="wv-review-head">
                          <span className="wv-rev-tag">
                            {r.type === 'insert' ? (
                              <PlusCircle size={12} />
                            ) : (
                              <MinusCircle size={12} />
                            )}
                            {r.type === 'insert' ? '插入' : '删除'} · {r.author}
                          </span>
                          <span>{formatDate(r.date)}</span>
                        </div>
                        <div className="wv-review-text">{r.text}</div>
                      </div>
                    ))}
                  </div>
                )}
              </>
            )}
          </div>
        )}

        {tab === 'files' && (
          <div className="wv-side-section">
            <div className="wv-group-label">最近打开（{recentFiles.length}）</div>
            {recentFiles.length === 0 ? (
              <div className="wv-empty-hint">暂无最近记录。</div>
            ) : (
              <ul className="wv-file-list">
                {recentFiles.map((f) => (
                  <li key={f.filePath}>
                    <button
                      type="button"
                      className={`wv-file-item ${
                        doc?.filePath === f.filePath ? 'is-active' : ''
                      }`}
                      onClick={() => onOpenFile(f.filePath)}
                      title={f.filePath}
                    >
                      <FileText size={14} className="wv-file-icon" />
                      <div className="wv-file-info">
                        <div className="wv-file-name">{f.fileName}</div>
                        <div className="wv-file-meta">
                          {formatBytes(f.sizeBytes)}
                        </div>
                      </div>
                    </button>
                  </li>
                ))}
              </ul>
            )}

            <div className="wv-group-label" style={{ marginTop: 14 }}>
              工作区文档（{workspaceFiles.length}）
            </div>
            {workspaceFiles.length === 0 ? (
              <div className="wv-empty-hint">当前工作区未扫描到 .docx 文件。</div>
            ) : (
              <ul className="wv-file-list">
                {workspaceFiles.map((f) => (
                  <li key={f.path}>
                    <button
                      type="button"
                      className={`wv-file-item ${
                        doc?.filePath === f.path ? 'is-active' : ''
                      }`}
                      onClick={() => onOpenFile(f.path)}
                      title={f.path}
                    >
                      <FileText size={14} className="wv-file-icon" />
                      <div className="wv-file-info">
                        <div className="wv-file-name">{f.name}</div>
                        <div className="wv-file-meta">{formatBytes(f.sizeBytes)}</div>
                      </div>
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </div>
        )}
      </div>
    </aside>
  );
};
