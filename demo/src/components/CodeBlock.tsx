import { useState } from 'react';

interface CodeBlockProps {
  title: string;
  code: string;
  copyable?: boolean;
  copyLabel?: string;
  copiedLabel?: string;
}

export function CodeBlock({
  title,
  code,
  copyable = false,
  copyLabel = '复制',
  copiedLabel = '已复制',
}: CodeBlockProps) {
  const [copied, setCopied] = useState(false);

  const handleCopy = () => {
    if (!navigator.clipboard) return;
    navigator.clipboard.writeText(code).then(() => {
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1200);
    });
  };

  return (
    <div className="code-block">
      <div className="code-head">
        <span>{title}</span>
        {copyable ? (
          <button type="button" onClick={handleCopy}>
            {copied ? copiedLabel : copyLabel}
          </button>
        ) : null}
      </div>
      <pre>{code}</pre>
    </div>
  );
}
