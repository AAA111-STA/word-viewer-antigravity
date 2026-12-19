import React, { useState, useEffect } from 'react';
import {
  FileText,
  FolderOpen,
  Upload,
  PanelLeft,
  Search,
  RefreshCw,
  ZoomIn,
  ZoomOut,
  Maximize2,
  Radio,
  Home,
  BookOpen,
  FileSpreadsheet,
  X,
  ChevronUp,
  ChevronDown,
} from 'lucide-react';

interface TopBarProps {
  currentPath: string;
  isUploaded: boolean;
  hasDocument: boolean;
  showSidePanel: boolean;
  onToggleSidePanel: () => void;
  onGoHome: () => void;
  onOpenPath: (path: string) => void;
  onOpenBrowser: () => void;
  onTriggerUpload: () => void;
  viewMode: 'page' | 'reflow';
  onChangeViewMode: (mode: 'page' | 'reflow') => void;
  zoom: number;
  fitWidth: boolean;
  onZoomChange: (zoom: number) => void;
  onToggleFitWidth: () => void;
  liveWatch: boolean;
  onToggleLiveWatch: () => void;
  onManualRefresh: () => void;
  isLoading: boolean;
  searchOpen: boolean;
  onToggleSearch: () => void;
  searchQuery: string;
  onSearchQueryChange: (q: string) => void;
  searchCount: number;
  searchActiveIndex: number;
  onSearchPrev: () => void;
  onSearchNext: () => void;
  canUseServer: boolean;
}

export const TopBar: React.FC<TopBarProps> = ({
  currentPath,
  isUploaded,
  hasDocument,
  showSidePanel,
  onToggleSidePanel,
  onGoHome,
  onOpenPath,
  onOpenBrowser,
  onTriggerUpload,
  viewMode,
  onChangeViewMode,
  zoom,
  fitWidth,
  onZoomChange,
  onToggleFitWidth,
  liveWatch,
  onToggleLiveWatch,
  onManualRefresh,
  isLoading,
  searchOpen,
  onToggleSearch,
  searchQuery,
  onSearchQueryChange,
  searchCount,
  searchActiveIndex,
  onSearchPrev,
  onSearchNext,
  canUseServer,
}) => {
  const [pathDraft, setPathDraft] = useState(currentPath);

  useEffect(() => {
    setPathDraft(currentPath);
  }, [currentPath]);

  const handleSubmitPath = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = pathDraft.trim();
    if (trimmed) {
      onOpenPath(trimmed);
    }
  };

  return (
    <header className="wv-topbar">
      <div className="wv-topbar-row">
        <div className="wv-btn-group">
          <button
            type="button"
            className={`wv-icon-btn ${showSidePanel ? 'is-active' : ''}`}
            onClick={onToggleSidePanel}
            title="切换侧边栏（大纲 / 批注 / 文件）"
          >
            <PanelLeft size={16} />
          </button>
          <button
            type="button"
            className="wv-icon-btn"
            onClick={onGoHome}
            title="返回主页"
          >
            <Home size={16} />
          </button>
        </div>

        <form className="wv-path-form" onSubmit={handleSubmitPath}>
          <FileText size={14} className="wv-path-icon" />
          <input
            type="text"
            className="wv-path-input"
            value={pathDraft}
            onChange={(e) => setPathDraft(e.target.value)}
            placeholder="输入任意本地 .docx 路径后按回车打开..."
            title={currentPath || '输入本机 .docx 路径'}
            disabled={!canUseServer && isUploaded}
          />
          {pathDraft && pathDraft !== currentPath && (
            <button type="submit" className="wv-path-go">
              打开
            </button>
          )}
        </form>

        <div className="wv-btn-group">
          {canUseServer && (
            <button
              type="button"
              className="wv-btn"
              onClick={onOpenBrowser}
              title="浏览本机任意盘符与文件夹"
            >
              <FolderOpen size={15} />
              <span className="wv-hide-sm">浏览</span>
            </button>
          )}
          <button
            type="button"
            className="wv-btn"
            onClick={onTriggerUpload}
            title="选择或拖拽 .docx 文件查看"
          >
            <Upload size={15} />
            <span className="wv-hide-sm">上传</span>
          </button>
        </div>
      </div>

      {hasDocument && (
        <div className="wv-topbar-row wv-toolbar-secondary">
          <div className="wv-segmented" role="group" aria-label="视图模式">
            <button
              type="button"
              className={`wv-seg-btn ${viewMode === 'page' ? 'is-active' : ''}`}
              onClick={() => onChangeViewMode('page')}
              title="高保真 Word 分页排版视图"
            >
              <FileSpreadsheet size={13} />
              <span>分页</span>
            </button>
            <button
              type="button"
              className={`wv-seg-btn ${viewMode === 'reflow' ? 'is-active' : ''}`}
              onClick={() => onChangeViewMode('reflow')}
              title="自适应窄栏流式阅读视图"
            >
              <BookOpen size={13} />
              <span>流式</span>
            </button>
          </div>

          <div className="wv-btn-group">
            <button
              type="button"
              className="wv-icon-btn"
              onClick={() => onZoomChange(Math.max(50, zoom - 10))}
              title="缩小"
            >
              <ZoomOut size={14} />
            </button>
            <button
              type="button"
              className={`wv-zoom-label ${fitWidth ? 'is-active' : ''}`}
              onClick={onToggleFitWidth}
              title={fitWidth ? '当前：适应窗口宽度（点击切回 100%）' : '点击适应窗口宽度'}
            >
              {fitWidth ? '适应' : `${zoom}%`}
            </button>
            <button
              type="button"
              className="wv-icon-btn"
              onClick={() => onZoomChange(Math.min(220, zoom + 10))}
              title="放大"
            >
              <ZoomIn size={14} />
            </button>
            <button
              type="button"
              className={`wv-icon-btn ${fitWidth ? 'is-active' : ''}`}
              onClick={onToggleFitWidth}
              title="适应窗口宽度"
            >
              <Maximize2 size={13} />
            </button>
          </div>

          <div className="wv-spacer" />

          <div className="wv-btn-group">
            <button
              type="button"
              className={`wv-icon-btn ${searchOpen ? 'is-active' : ''}`}
              onClick={onToggleSearch}
              title="页内搜索 (Ctrl+F)"
            >
              <Search size={14} />
            </button>

            {!isUploaded && canUseServer && (
              <>
                <button
                  type="button"
                  className={`wv-live-btn ${liveWatch ? 'is-live' : ''}`}
                  onClick={onToggleLiveWatch}
                  title={
                    liveWatch
                      ? '实时预览已开启：文档被 AI 或 Word/WPS 保存后自动刷新'
                      : '点击开启文档变更实时预览'
                  }
                >
                  <Radio size={13} />
                  <span>实时</span>
                </button>
                <button
                  type="button"
                  className="wv-icon-btn"
                  onClick={onManualRefresh}
                  disabled={isLoading}
                  title="立即重新加载文档"
                >
                  <RefreshCw size={14} className={isLoading ? 'wv-spin' : ''} />
                </button>
              </>
            )}
          </div>
        </div>
      )}

      {hasDocument && searchOpen && (
        <div className="wv-searchbar">
          <Search size={14} className="wv-search-icon" />
          <input
            type="text"
            className="wv-search-input"
            value={searchQuery}
            onChange={(e) => onSearchQueryChange(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                if (e.shiftKey) onSearchPrev();
                else onSearchNext();
              } else if (e.key === 'Escape') {
                onToggleSearch();
              }
            }}
            placeholder="在文档中搜索关键词..."
            autoFocus
          />
          <span className="wv-search-count">
            {searchQuery.trim()
              ? searchCount > 0
                ? `${searchActiveIndex + 1} / ${searchCount}`
                : '无匹配'
              : ''}
          </span>
          <button
            type="button"
            className="wv-icon-btn"
            onClick={onSearchPrev}
            disabled={searchCount === 0}
            title="上一个 (Shift+Enter)"
          >
            <ChevronUp size={14} />
          </button>
          <button
            type="button"
            className="wv-icon-btn"
            onClick={onSearchNext}
            disabled={searchCount === 0}
            title="下一个 (Enter)"
          >
            <ChevronDown size={14} />
          </button>
          <button
            type="button"
            className="wv-icon-btn"
            onClick={onToggleSearch}
            title="关闭搜索"
          >
            <X size={14} />
          </button>
        </div>
      )}
    </header>
  );
};
