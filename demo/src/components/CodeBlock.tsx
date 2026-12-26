import { useState } from 'react';

interface CodeBlockProps {
  title: string;
  code: string;
  copyable?: boolean;
}

export function CodeBlock({ title, code, copyable = false }: CodeBlockProps) {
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
            {copied ? '已复制' : '复制'}
          </button>
        ) : null}
      </div>
      <pre>{code}</pre>
    </div>
  );
}
