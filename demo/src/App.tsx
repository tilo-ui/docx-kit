import { useEffect, useState } from 'react';
import rawData from './data/demo-data.json';
import type { DemoData } from './types';
import { CodeBlock } from './components/CodeBlock';
import { MarkdownView } from './components/MarkdownView';
import {
  COL_HEADER_EN,
  GENRE_LABELS_EN,
  LANG_STORAGE_KEY,
  UI_TEXT,
  detectInitialLocale,
  getDownloadDisplay,
  type Locale,
  type TabId,
} from './i18n';

const data = rawData as DemoData;

const TAB_ORDER: TabId[] = [
  'overview',
  'readme',
  'genres',
  'markdown',
  'html',
  'table',
  'replace',
  'diff',
  'comments',
  'template',
  'inspect',
];

function translateDefaultLabel(locale: Locale, value: string, fallback: string): string {
  if (locale === 'zh') return value;
  return value === '继承默认' ? fallback : value;
}

export function App() {
  const [locale, setLocale] = useState<Locale>(detectInitialLocale);
  const [activeTab, setActiveTab] = useState<TabId>('overview');
  const [dark, setDark] = useState(false);
  const [copiedInstall, setCopiedInstall] = useState(false);

  const t = UI_TEXT[locale];

  useEffect(() => {
    document.documentElement.lang = locale === 'zh' ? 'zh-CN' : 'en';
    document.title = t.docTitle;
    try {
      window.localStorage.setItem(LANG_STORAGE_KEY, locale);
    } catch {
      // 忽略隐私模式或禁用存储异常
    }
  }, [locale, t.docTitle]);

  const toggleLocale = () => {
    setLocale((prev) => (prev === 'zh' ? 'en' : 'zh'));
  };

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

  const mdViewLabels = {
    previewLabel: t.preview,
    sourceLabel: t.sourceMd,
    copyLabel: t.copy,
    copiedLabel: t.copied,
    viewToggleAria: t.viewToggleAria,
  };

  const codeCopyLabels = {
    copyLabel: t.copy,
    copiedLabel: t.copied,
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
              href="https://tilo.work"
              target="_blank"
              rel="noreferrer"
            >
              tilo.work
            </a>
            <a
              className="btn"
              href="https://github.com/tilo-ui/docx-kit"
              target="_blank"
              rel="noreferrer"
            >
              GitHub
            </a>
            <button
              className="btn"
              type="button"
              onClick={toggleLocale}
              aria-label="Switch language"
            >
              {t.switchLangLabel}
            </button>
            <button className="btn" type="button" onClick={toggleTheme}>
              {dark ? t.themeLight : t.themeDark}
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
              {t.downloadSamples}
            </button>
          </div>
        </div>
      </header>

      <main className="container">
        <section className="hero">
          <div>
            <div className="hero-eyebrow">
              <span className="badge">{t.heroEyebrowPython}</span>
              <span className="badge">{t.heroEyebrowZeroPrivate}</span>
              <span className="badge">{t.heroEyebrowRenderer}</span>
            </div>
            <h1>
              {t.heroTitleLine1}
              <br />
              {t.heroTitleLine2}
            </h1>
            <p>
              {t.heroDescBefore}
              <code>.docx</code>
              {t.heroDescAfter}
            </p>
            <div className="install-box">
              <code>pip install tilo-docx-kit</code>
              <button className="copy-btn" type="button" onClick={copyInstall}>
                {copiedInstall ? t.copied : t.copy}
              </button>
            </div>
          </div>

          <aside className="stats-card">
            <div className="stats-grid">
              <div className="stat">
                <div className="stat-value">10</div>
                <div className="stat-label">{t.statGenres}</div>
              </div>
              <div className="stat">
                <div className="stat-value">3</div>
                <div className="stat-label">{t.statDeps}</div>
              </div>
              <div className="stat">
                <div className="stat-value">8</div>
                <div className="stat-label">{t.statOoxml}</div>
              </div>
              <div className="stat">
                <div className="stat-value">MIT</div>
                <div className="stat-label">{t.statLicense}</div>
              </div>
            </div>
            <div className="deps-row">
              {t.runtimeDeps}
              <code>python-docx</code> <code>pydantic</code> <code>lxml</code>
            </div>
          </aside>
        </section>

        <nav className="tabs" role="tablist" aria-label={t.tabsAria}>
          {TAB_ORDER.map((tabId) => (
            <button
              key={tabId}
              type="button"
              role="tab"
              aria-selected={activeTab === tabId}
              className={`tab-btn${activeTab === tabId ? ' active' : ''}`}
              onClick={() => setActiveTab(tabId)}
            >
              {t.tabs[tabId]}
            </button>
          ))}
        </nav>

        {activeTab === 'overview' && (
          <section>
            <div className="card-grid">
              {t.cards.map((card) => (
                <div className="card" key={card.title}>
                  <h3>{card.title}</h3>
                  <p>
                    {card.desc}
                    {card.code ? <code>{card.code}</code> : null}
                    {card.descAfter ?? ''}
                  </p>
                </div>
              ))}
            </div>

            <div id="downloads" style={{ marginTop: 28 }}>
              <div className="section-head">
                <h2>{t.downloadsHeading}</h2>
                <span className="badge">
                  {t.builtAtPrefix}
                  {data.built_at}
                </span>
              </div>
              <div className="downloads-grid">
                {data.downloads.map((d) => {
                  const display = getDownloadDisplay(locale, d);
                  return (
                    <div className="download-item" key={d.href}>
                      <div>
                        <strong>{display.title}</strong>
                        <div className="download-meta">
                          {display.desc} · {d.size}
                        </div>
                      </div>
                      <a className="btn" href={d.href} download>
                        {t.downloadBtn}
                      </a>
                    </div>
                  );
                })}
              </div>
            </div>
          </section>
        )}

        {activeTab === 'readme' && (
          <section>
            <div className="section-head">
              <h2>{t.readmeHeading}</h2>
              <span className="badge">{t.readmeSourceBadge}</span>
            </div>
            {t.readmeEnNote ? <p className="section-caption">{t.readmeEnNote}</p> : null}
            <MarkdownView
              title={locale === 'en' ? 'README.en.md' : 'README.md'}
              content={locale === 'en' && data.readme_en_md ? data.readme_en_md : data.readme_md}
              {...mdViewLabels}
            />
          </section>
        )}

        {activeTab === 'genres' && (
          <section>
            <div className="section-head">
              <h2>{t.genresHeading}</h2>
            </div>
            <div className="table-wrap">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>{t.genreCols.key}</th>
                    <th>{t.genreCols.label}</th>
                    <th>{t.genreCols.font}</th>
                    <th>{t.genreCols.bodyPt}</th>
                    <th>{t.genreCols.lineSpacing}</th>
                    <th>{t.genreCols.margins}</th>
                    <th>{t.genreCols.toc}</th>
                    <th>{t.genreCols.signature}</th>
                  </tr>
                </thead>
                <tbody>
                  {data.genres.map((g) => (
                    <tr key={g.key}>
                      <td>
                        <code>{g.key}</code>
                      </td>
                      <td>{locale === 'en' ? GENRE_LABELS_EN[g.key] || g.label : g.label}</td>
                      <td>{translateDefaultLabel(locale, g.font, t.inheritDefault)}</td>
                      <td>{translateDefaultLabel(locale, g.body_pt, t.inheritDefault)}</td>
                      <td>{translateDefaultLabel(locale, g.line_spacing, t.inheritDefault)}</td>
                      <td>{translateDefaultLabel(locale, g.margins, t.inheritDefault)}</td>
                      <td>
                        {g.include_toc ? <span className="pill-ok">{t.tocOn}</span> : t.tocOff}
                      </td>
                      <td>
                        {g.borderless_signature ? (
                          <span className="pill-ok">{t.sigBorderless}</span>
                        ) : (
                          t.sigStandard
                        )}
                      </td>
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
              <h2>{t.markdownHeading}</h2>
              <a className="btn btn-primary" href="outputs/complaint_judicial.docx" download>
                {t.downloadComplaint}
              </a>
            </div>
            {t.sampleLangNote ? <p className="section-caption">{t.sampleLangNote}</p> : null}
            <div className="split">
              <div className="stack-md">
                <CodeBlock
                  title="python"
                  code={data.snippets.markdown}
                  copyable
                  {...codeCopyLabels}
                />
                <MarkdownView
                  title="sample_complaint.md"
                  content={data.sample_complaint_md}
                  maxHeight={460}
                  {...mdViewLabels}
                />
              </div>
              <div className="paper-col">
                <p className="section-caption">
                  {t.complaintCaptionBefore}
                  <code>complaint_judicial.docx</code>
                  {t.complaintCaptionMiddle}
                  <code>docx_to_html</code>
                  {t.complaintCaptionAfter}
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
              <h2>{t.htmlHeading}</h2>
              <a className="btn btn-primary" href="outputs/contract_merged_table.docx" download>
                {t.downloadContract}
              </a>
            </div>
            {t.sampleLangNote ? <p className="section-caption">{t.sampleLangNote}</p> : null}
            <div className="split">
              <div className="stack-md">
                <CodeBlock title="python" code={data.snippets.html} copyable {...codeCopyLabels} />
                <CodeBlock
                  title="sample_contract.html"
                  code={data.sample_contract_html}
                  copyable
                  {...codeCopyLabels}
                />
              </div>
              <div className="paper-col">
                <p className="section-caption">
                  {t.contractCaptionBefore}
                  <code>contract_merged_table.docx</code>
                  {t.contractCaptionMiddle}
                  <code>docx_to_html</code>
                  {t.contractCaptionAfter}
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
              <h2>{t.tableHeading}</h2>
              <span className="badge">{t.tableWidthBadge}</span>
            </div>
            <div className="card">
              <p style={{ marginBottom: 8 }}>
                {t.tableDescBefore}
                <code>analyze_column_densities</code>
                {t.tableDescMiddle}
                <code>allocate_column_widths</code>
                {t.tableDescAfter}
              </p>
              <div className="colwidth-bar">
                {data.colwidth_items.map((item) => {
                  const colName =
                    locale === 'en' ? COL_HEADER_EN[item.header] || item.header : item.header;
                  return (
                    <div
                      key={item.header}
                      className="colwidth-seg"
                      style={{ width: `${item.ratio_pct}%`, background: item.color }}
                    >
                      {colName} {item.ratio_pct}%
                    </div>
                  );
                })}
              </div>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>{t.tableCols.name}</th>
                    <th>{t.tableCols.density}</th>
                    <th>{t.tableCols.width}</th>
                    <th>{t.tableCols.ratio}</th>
                  </tr>
                </thead>
                <tbody>
                  {data.colwidth_items.map((item) => {
                    const colName =
                      locale === 'en' ? COL_HEADER_EN[item.header] || item.header : item.header;
                    return (
                      <tr key={item.header}>
                        <td>{colName}</td>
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
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {activeTab === 'replace' && (
          <section>
            <div className="section-head">
              <h2>{t.replaceHeading}</h2>
              <a className="btn btn-primary" href={data.downloads[2]?.href} download>
                {t.downloadReplaced}
              </a>
            </div>
            {t.sampleLangNote ? <p className="section-caption">{t.sampleLangNote}</p> : null}
            <div style={{ marginBottom: 16 }}>
              <CodeBlock
                title="python"
                code={data.snippets.replace}
                copyable
                {...codeCopyLabels}
              />
            </div>
            <div className="split">
              <CodeBlock title={t.replaceDryRunTitle} code={data.replace_dry_run_json} />
              <CodeBlock title={t.replaceApplyTitle} code={data.replace_apply_json} />
            </div>
          </section>
        )}

        {activeTab === 'diff' && (
          <section>
            <div className="section-head">
              <h2>{t.diffHeading}</h2>
              <button
                type="button"
                className="btn"
                onClick={() => setActiveTab('comments')}
              >
                {t.jumpToComments}
              </button>
            </div>
            {t.sampleLangNote ? <p className="section-caption">{t.sampleLangNote}</p> : null}
            <div className="risk-bar">
              <span className="risk-pill risk-high">
                {t.riskHigh} {data.diff_risk_counts.high}
              </span>
              <span className="risk-pill risk-medium">
                {t.riskMedium} {data.diff_risk_counts.medium}
              </span>
              <span className="risk-pill risk-low">
                {t.riskLow} {data.diff_risk_counts.low}
              </span>
              <span className="download-meta">
                {t.suggestedCountPrefix}
                {data.diff_suggested_actions.length}
                {t.suggestedCountSuffix}
              </span>
            </div>
            {data.diff_suggested_actions.length > 0 && (
              <div className="card" style={{ marginBottom: 16 }}>
                <h3>{t.suggestedHeading}</h3>
                <div className="action-list">
                  {data.diff_suggested_actions.map((action, idx) => (
                    <div className="action-item" key={`${action.target_text}-${idx}`}>
                      <code>{action.target_text}</code>
                      <span>{action.comment}</span>
                    </div>
                  ))}
                </div>
              </div>
            )}
            <div style={{ marginBottom: 16 }}>
              <CodeBlock title="python" code={data.snippets.diff} copyable {...codeCopyLabels} />
            </div>
            <div className="split">
              <MarkdownView
                title="diff_report.md"
                content={data.diff_md}
                maxHeight={460}
                {...mdViewLabels}
              />
              <div>
                <p className="section-caption">{t.diffJsonCaption}</p>
                <CodeBlock title="WordJobResult JSON" code={data.diff_json} />
              </div>
            </div>
          </section>
        )}

        {activeTab === 'comments' && (
          <section>
            <div className="section-head">
              <h2>{t.commentsHeading}</h2>
              {data.commented_href ? (
                <a className="btn btn-primary" href={data.commented_href} download>
                  {t.downloadCommented}
                </a>
              ) : null}
            </div>
            {t.sampleLangNote ? <p className="section-caption">{t.sampleLangNote}</p> : null}
            <div className="split" style={{ marginBottom: 16 }}>
              <CodeBlock
                title="python"
                code={data.snippets.comments}
                copyable
                {...codeCopyLabels}
              />
              <CodeBlock
                title={t.commentsCliTitle}
                code={data.snippets.comments_cli}
                copyable
                {...codeCopyLabels}
              />
            </div>
            <CodeBlock title={t.commentsJsonTitle} code={data.comments_json} />
          </section>
        )}

        {activeTab === 'template' && (
          <section>
            <div className="section-head">
              <h2>{t.templateHeading}</h2>
              <a className="btn btn-primary" href={data.template_href} download>
                {t.downloadTemplate}
              </a>
            </div>
            <div className="card" style={{ marginBottom: 16 }}>
              <div className="meta-grid">
                <div>
                  <div className="download-meta">{t.templateMode}</div>
                  <code>{data.template_profile_summary.extraction_mode}</code>
                </div>
                <div>
                  <div className="download-meta">{t.templatePageSize}</div>
                  <code>{data.template_profile_summary.page_size}</code>
                </div>
                <div>
                  <div className="download-meta">{t.templateMargins}</div>
                  <code>{data.template_profile_summary.margins}</code>
                </div>
                <div>
                  <div className="download-meta">{t.templateAnchors}</div>
                  <code>
                    {data.template_profile_summary.matched_anchor_count} /{' '}
                    {data.template_profile_summary.missing_anchor_count}
                  </code>
                </div>
              </div>
              <div className="deps-row">
                {t.templateStyleLayers}
                {data.template_profile_summary.style_keys.map((key) => (
                  <code key={key} style={{ marginRight: 6 }}>
                    {key}
                  </code>
                ))}
              </div>
            </div>
            <div className="split">
              <CodeBlock
                title="python"
                code={data.snippets.template}
                copyable
                {...codeCopyLabels}
              />
              <CodeBlock title={t.templateJsonTitle} code={data.template_profile_json} />
            </div>
          </section>
        )}

        {activeTab === 'inspect' && (
          <section>
            <div className="section-head">
              <h2>{t.inspectHeading}</h2>
              <a className="btn" href="outputs/inspect_report.json" download>
                {t.downloadJson}
              </a>
            </div>
            <div style={{ marginBottom: 16 }}>
              <CodeBlock
                title="python"
                code={data.snippets.inspect}
                copyable
                {...codeCopyLabels}
              />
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
            · MIT License © 2026{' '}
            <a href="https://tilo.work" target="_blank" rel="noreferrer">
              Tilo Work
            </a>
          </div>
          <div>
            {t.footerMdBy} <code>@tilo-ui/content-kit</code> · {t.footerGeneratedBy}{' '}
            <code>demo/build_demo.py</code>.
          </div>
        </footer>
      </main>
    </>
  );
}
