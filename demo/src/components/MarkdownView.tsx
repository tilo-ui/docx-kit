import { useState } from 'react';
import { MarkdownContent } from '@tilo-ui/content-kit/markdown';
import { CodeBlock } from './CodeBlock';

interface MarkdownViewProps {
  title: string;
  content: string;
  defaultMode?: 'rendered' | 'source';
  showToggle?: boolean;
  maxHeight?: number;
  previewLabel?: string;
  sourceLabel?: string;
  copyLabel?: string;
  copiedLabel?: string;
  viewToggleAria?: string;
}

/** 使用 @tilo-ui/content-kit/markdown 的 MarkdownContent 渲染 Markdown 文档，支持与源码切换对照。 */
export function MarkdownView({
  title,
  content,
  defaultMode = 'rendered',
  showToggle = true,
  maxHeight,
  previewLabel = '渲染预览',
  sourceLabel = '原始 MD',
  copyLabel = '复制',
  copiedLabel = '已复制',
  viewToggleAria = '视图切换',
}: MarkdownViewProps) {
  const [mode, setMode] = useState<'rendered' | 'source'>(defaultMode);

  if (mode === 'source') {
    return (
      <div className="md-panel">
        <div className="md-panel-head">
          <span className="md-panel-title">{title}</span>
          {showToggle ? (
            <div className="segmented" role="group" aria-label={viewToggleAria}>
              <button
                type="button"
                className="seg-btn"
                onClick={() => setMode('rendered')}
              >
                {previewLabel}
              </button>
              <button type="button" className="seg-btn active">
                {sourceLabel}
              </button>
            </div>
          ) : null}
        </div>
        <CodeBlock
          title="markdown"
          code={content}
          copyable
          copyLabel={copyLabel}
          copiedLabel={copiedLabel}
        />
      </div>
    );
  }

  return (
    <div className="md-panel">
      <div className="md-panel-head">
        <span className="md-panel-title">
          {title}
          <span className="md-engine-tag">@tilo-ui/content-kit</span>
        </span>
        {showToggle ? (
          <div className="segmented" role="group" aria-label={viewToggleAria}>
            <button type="button" className="seg-btn active">
              {previewLabel}
            </button>
            <button
              type="button"
              className="seg-btn"
              onClick={() => setMode('source')}
            >
              {sourceLabel}
            </button>
          </div>
        ) : null}
      </div>
      <div
        className="md-surface"
        style={maxHeight ? { maxHeight: `${maxHeight}px`, overflowY: 'auto' } : undefined}
      >
        <MarkdownContent content={content} />
      </div>
    </div>
  );
}
