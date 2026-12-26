import { useState } from 'react';
import rawData from './data/demo-data.json';
import type { DemoData } from './types';
import { CodeBlock } from './components/CodeBlock';
import { MarkdownView } from './components/MarkdownView';

const data = rawData as DemoData;

type TabId =
  | 'overview'
  | 'readme'
  | 'genres'
  | 'markdown'
  | 'html'
  | 'table'
  | 'replace'
  | 'diff'
  | 'inspect';

const TABS: Array<{ id: TabId; label: string }> = [
  { id: 'overview', label: '能力概览' },
  { id: 'readme', label: 'README 文档' },
  { id: 'genres', label: '文种预设' },
  { id: 'markdown', label: 'Markdown → DOCX' },
  { id: 'html', label: 'HTML 合并表格' },
  { id: 'table', label: '自适应列宽' },
  { id: 'replace', label: '两阶段替换' },
  { id: 'diff', label: '差异对比' },
  { id: 'inspect', label: '模板体检' },
];

export function App() {
  const [activeTab, setActiveTab] = useState<TabId>('overview');
  const [dark, setDark] = useState(false);
  const [copiedInstall, setCopiedInstall] = useState(false);

  const toggleTheme = () => {
    const next = !dark;
    setDark(next);
    document.documentElement.setAttribute('data-theme', next ? 'dark' : 'light');
  };

  const copyInstall = () => {
    if (!navigator.clipboard) return;
    navigator.clipboard.writeText('pip install tilo-docx-kit').then(() => {
      setCopiedInstall(true);
      window.setTimeout(() => setCopiedInstall(false), 1200);
    });
  };

  return (
    <>
      <header className="topbar">
        <div className="topbar-inner">
          <div className="brand">
            <img className="brand-logo" src="assets/tilo_logo_512.png" alt="Tilo" />
            <span>tilo-docx-kit</span>
            <span className="badge">v{data.version}</span>
            <span className="badge badge-mit">MIT</span>
          </div>
          <div className="topbar-actions">
            <a
              className="btn"
              href="https://github.com/tilo-ui/docx-kit"
              target="_blank"
              rel="noreferrer"
            >
              GitHub
            </a>
            <button className="btn" type="button" onClick={toggleTheme}>
              {dark ? '浅色主题' : '深色主题'}
            </button>
            <button
              className="btn btn-primary"
              type="button"
              onClick={() => {
                setActiveTab('overview');
                window.setTimeout(() => {
                  document.getElementById('downloads')?.scrollIntoView({ behavior: 'smooth' });
                }, 0);
              }}
            >
              下载真实样本
            </button>
          </div>
        </div>
      </header>

      <main className="container">
        <section className="hero">
          <div>
            <div className="hero-eyebrow">
              <span className="badge">Python ≥ 3.12</span>
              <span className="badge">零内部私有依赖</span>
              <span className="badge">MD 渲染：@tilo-ui/content-kit</span>
            </div>
            <h1>
              面向法律与正式文书的
              <br />
              Word DOCX 排版与质检内核
            </h1>
            <p>
              支持 Markdown / 富文本 HTML / TipTap JSON 直转高保真 <code>.docx</code>，
              内置 10 类法律文种预设、自适应表格列宽、合并单元格、两阶段批量替换、
              原生修订定稿与双文档差异对比。
            </p>
            <div className="install-box">
              <code>pip install tilo-docx-kit</code>
              <button className="copy-btn" type="button" onClick={copyInstall}>
                {copiedInstall ? '已复制' : '复制'}
              </button>
            </div>
          </div>

          <aside className="stats-card">
            <div className="stats-grid">
              <div className="stat">
                <div className="stat-value">10</div>
                <div className="stat-label">法律文种版式预设</div>
              </div>
              <div className="stat">
                <div className="stat-value">3</div>
                <div className="stat-label">公网运行时依赖</div>
              </div>
              <div className="stat">
                <div className="stat-value">8</div>
                <div className="stat-label">高风险 OOXML 保护项</div>
              </div>
              <div className="stat">
                <div className="stat-value">MIT</div>
                <div className="stat-label">开源许可协议</div>
              </div>
            </div>
            <div className="deps-row">
              运行时依赖：<code>python-docx</code> <code>pydantic</code> <code>lxml</code>
            </div>
          </aside>
        </section>

        <nav className="tabs" role="tablist" aria-label="功能演示">
          {TABS.map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.id}
              className={`tab-btn${activeTab === tab.id ? ' active' : ''}`}
              onClick={() => setActiveTab(tab.id)}
            >
              {tab.label}
            </button>
          ))}
        </nav>

        {activeTab === 'overview' && (
          <section>
            <div className="card-grid">
              <div className="card">
                <h3>司法与正式文书排版</h3>
                <p>提供起诉状、上诉状、答辩状、合同、法律意见书、证据目录等 10 类预设，自动处理页边距、行距与签署区防孤行。</p>
              </div>
              <div className="card">
                <h3>HTML / TipTap 无依赖直转</h3>
                <p>内置纯标准库 HTML → ProseMirror AST 解析器，支持 <code>colspan</code> / <code>rowspan</code> 合并与无框签署表，并可反向转回 HTML。</p>
              </div>
              <div className="card">
                <h3>自适应表格列宽</h3>
                <p>基于列内容密度计算比例并约束在版心宽度内，防止窄列折行过碎或宽列溢出页面。</p>
              </div>
              <div className="card">
                <h3>两阶段批量查找替换</h3>
                <p>先 Dry-Run 产出 <code>plan_token</code> 与风险扫描结果，再凭令牌生成替换副本；原件只读不变。</p>
              </div>
              <div className="card">
                <h3>原生修订与结构对比</h3>
                <p>识别未知修订元素即 Fail-Closed 阻断，避免静默漏处理；支持输出人读 Markdown 与机器可读 JSON 差异报告。</p>
              </div>
              <div className="card">
                <h3>模板体检与损坏取证</h3>
                <p>流式 ZIP 炸弹与 XXE 防护；静态校验标题样式、页码域、字体白名单，并输出统一 <code>WordJobResult</code> 信封。</p>
              </div>
            </div>

            <div id="downloads" style={{ marginTop: 28 }}>
              <div className="section-head">
                <h2>真实生成样本（本页构建时由 SDK 实时产出）</h2>
                <span className="badge">构建时间：{data.built_at}</span>
              </div>
              <div className="downloads-grid">
                {data.downloads.map((d) => (
                  <div className="download-item" key={d.href}>
                    <div>
                      <strong>{d.title}</strong>
                      <div className="download-meta">
                        {d.desc} · {d.size}
                      </div>
                    </div>
                    <a className="btn" href={d.href} download>
                      下载
                    </a>
                  </div>
                ))}
              </div>
            </div>
          </section>
        )}

        {activeTab === 'readme' && (
          <section>
            <div className="section-head">
              <h2>README.md 文档</h2>
              <span className="badge">数据源：README.md</span>
            </div>
            <MarkdownView title="README.md" content={data.readme_md} />
          </section>
        )}

        {activeTab === 'genres' && (
          <section>
            <div className="section-head">
              <h2>10 类法律文种预设（直接读取自 genre_profiles.py）</h2>
            </div>
            <div className="table-wrap">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>枚举键</th>
                    <th>中文名称</th>
                    <th>字体</th>
                    <th>正文字号</th>
                    <th>行距</th>
                    <th>页边距（上/下/左/右）</th>
                    <th>目录</th>
                    <th>签署区</th>
                  </tr>
                </thead>
                <tbody>
                  {data.genres.map((g) => (
                    <tr key={g.key}>
                      <td>
                        <code>{g.key}</code>
                      </td>
                      <td>{g.label}</td>
                      <td>{g.font}</td>
                      <td>{g.body_pt}</td>
                      <td>{g.line_spacing}</td>
                      <td>{g.margins}</td>
                      <td>{g.include_toc ? <span className="pill-ok">默认开启</span> : '关闭'}</td>
                      <td>{g.borderless_signature ? <span className="pill-ok">无框</span> : '标准'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {activeTab === 'markdown' && (
          <section>
            <div className="section-head">
              <h2>司法公文 Markdown → DOCX（左侧 content-kit 预览，右侧真实 DOCX 还原）</h2>
              <a className="btn btn-primary" href="outputs/complaint_judicial.docx" download>
                下载 complaint_judicial.docx
              </a>
            </div>
            <div className="split">
              <div className="stack-md">
                <CodeBlock title="python" code={data.snippets.markdown} copyable />
                <MarkdownView
                  title="sample_complaint.md"
                  content={data.sample_complaint_md}
                  maxHeight={460}
                />
              </div>
              <div className="paper-col">
                <p className="section-caption">
                  真实 <code>complaint_judicial.docx</code> 经 <code>docx_to_html</code> 反解预览
                </p>
                <div className="paper-frame">
                  <div
                    className="paper"
                    dangerouslySetInnerHTML={{ __html: data.complaint_html }}
                  />
                </div>
              </div>
            </div>
          </section>
        )}

        {activeTab === 'html' && (
          <section>
            <div className="section-head">
              <h2>HTML 合并单元格与无框签署表 → DOCX</h2>
              <a className="btn btn-primary" href="outputs/contract_merged_table.docx" download>
                下载 contract_merged_table.docx
              </a>
            </div>
            <div className="split">
              <div className="stack-md">
                <CodeBlock title="python" code={data.snippets.html} copyable />
                <CodeBlock
                  title="sample_contract.html"
                  code={data.sample_contract_html}
                  copyable
                />
              </div>
              <div className="paper-col">
                <p className="section-caption">
                  真实 <code>contract_merged_table.docx</code> 经 <code>docx_to_html</code> 反解预览
                </p>
                <div className="paper-frame">
                  <div
                    className="paper"
                    dangerouslySetInnerHTML={{ __html: data.contract_preview_html }}
                  />
                </div>
              </div>
            </div>
          </section>
        )}

        {activeTab === 'table' && (
          <section>
            <div className="section-head">
              <h2>自适应表格列宽分配（真实算法输出）</h2>
              <span className="badge">版心宽度 6.27 in（A4）</span>
            </div>
            <div className="card">
              <p style={{ marginBottom: 8 }}>
                输入 4 列证据清单示例，由 <code>analyze_column_densities</code> 与{' '}
                <code>allocate_column_widths</code> 计算得到：
              </p>
              <div className="colwidth-bar">
                {data.colwidth_items.map((item) => (
                  <div
                    key={item.header}
                    className="colwidth-seg"
                    style={{ width: `${item.ratio_pct}%`, background: item.color }}
                  >
                    {item.header} {item.ratio_pct}%
                  </div>
                ))}
              </div>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>列名</th>
                    <th>内容密度分</th>
                    <th>分配列宽</th>
                    <th>占比</th>
                  </tr>
                </thead>
                <tbody>
                  {data.colwidth_items.map((item) => (
                    <tr key={item.header}>
                      <td>{item.header}</td>
                      <td>
                        <code>{item.density}</code>
                      </td>
                      <td>
                        <code>{item.width_in} in</code>
                      </td>
                      <td>
                        <code>{item.ratio_pct}%</code>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {activeTab === 'replace' && (
          <section>
            <div className="section-head">
              <h2>两阶段批量查找替换（Dry-Run → Apply）</h2>
              <a className="btn btn-primary" href={data.downloads[2]?.href} download>
                下载替换后副本
              </a>
            </div>
            <div style={{ marginBottom: 16 }}>
              <CodeBlock title="python" code={data.snippets.replace} copyable />
            </div>
            <div className="split">
              <CodeBlock
                title="阶段一：Dry-Run 输出（含 plan_token）"
                code={data.replace_dry_run_json}
              />
              <CodeBlock title="阶段二：Apply 输出" code={data.replace_apply_json} />
            </div>
          </section>
        )}

        {activeTab === 'diff' && (
          <section>
            <div className="section-head">
              <h2>双文档差异对比（原合同 vs 替换定稿副本）</h2>
            </div>
            <div style={{ marginBottom: 16 }}>
              <CodeBlock title="python" code={data.snippets.diff} copyable />
            </div>
            <div className="split">
              <MarkdownView title="diff_report.md" content={data.diff_md} maxHeight={460} />
              <div>
                <p className="section-caption">结构化差异结果</p>
                <CodeBlock title="WordJobResult JSON" code={data.diff_json} />
              </div>
            </div>
          </section>
        )}

        {activeTab === 'inspect' && (
          <section>
            <div className="section-head">
              <h2>模板静态体检报告（WordJobResult）</h2>
              <a className="btn" href="outputs/inspect_report.json" download>
                下载 JSON
              </a>
            </div>
            <div style={{ marginBottom: 16 }}>
              <CodeBlock title="python" code={data.snippets.inspect} copyable />
            </div>
            <CodeBlock title="inspect_report.json" code={data.inspect_json} />
          </section>
        )}

        <footer className="footer">
          <div>
            <code>tilo-docx-kit</code> v{data.version} ·{' '}
            <a
              href="https://github.com/tilo-ui/docx-kit"
              target="_blank"
              rel="noreferrer"
            >
              github.com/tilo-ui/docx-kit
            </a>{' '}
            · MIT License © 2026 Tilo Work
          </div>
          <div>
            Markdown 渲染由 <code>@tilo-ui/content-kit</code> 提供 · 数据由{' '}
            <code>demo/build_demo.py</code> 生成。
          </div>
        </footer>
      </main>
    </>
  );
}
