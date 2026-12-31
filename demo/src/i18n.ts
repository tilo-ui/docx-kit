export type Locale = 'zh' | 'en';

export type TabId =
  | 'overview'
  | 'readme'
  | 'genres'
  | 'markdown'
  | 'html'
  | 'table'
  | 'replace'
  | 'diff'
  | 'comments'
  | 'template'
  | 'inspect';

export const LANG_STORAGE_KEY = 'docx-kit-demo-lang';

export function detectInitialLocale(): Locale {
  if (typeof window === 'undefined') return 'zh';
  const params = new URLSearchParams(window.location.search);
  const queryLang = params.get('lang');
  if (queryLang === 'en' || queryLang === 'zh') return queryLang;
  try {
    const saved = window.localStorage.getItem(LANG_STORAGE_KEY);
    if (saved === 'en' || saved === 'zh') return saved;
  } catch {
    // 忽略隐私模式或禁用存储异常
  }
  return window.navigator.language.toLowerCase().startsWith('zh') ? 'zh' : 'en';
}

export const GENRE_LABELS_EN: Record<string, string> = {
  complaint: 'Complaint',
  appeal: 'Appeal',
  defense: 'Defense Statement',
  procedural: 'Procedural Motion',
  contract: 'Contract / Agreement',
  legal_opinion: 'Legal Opinion / Brief',
  letter: 'Demand / Legal Letter',
  review_opinion: 'Review Opinion',
  evidence_catalog: 'Evidence Catalog',
  general: 'General Document',
};

export const COL_HEADER_EN: Record<string, string> = {
  序号: 'No.',
  证据名称: 'Evidence Title',
  证明目的: 'Purpose of Proof',
  页码: 'Pages',
};

export const DOWNLOAD_TEXT_EN: Record<string, { title: string; desc: string }> = {
  'outputs/complaint_judicial.docx': {
    title: 'Civil Complaint (Judicial Layout)',
    desc: 'Generated via parse_judicial_markdown_to_docx',
  },
  'outputs/contract_merged_table.docx': {
    title: 'Service Quotation (Merged Cells + Borderless Signature)',
    desc: 'Generated via built-in stdlib parse_html_to_docx',
  },
  'outputs/inspect_report.json': {
    title: 'Template Inspection JSON Report',
    desc: 'WordJobResult (word_ops.v1 strict snake_case)',
  },
};

export function getDownloadDisplay(
  locale: Locale,
  item: { title: string; desc: string; href: string },
): { title: string; desc: string } {
  if (locale === 'zh') return { title: item.title, desc: item.desc };
  if (DOWNLOAD_TEXT_EN[item.href]) return DOWNLOAD_TEXT_EN[item.href];
  if (item.href.startsWith('outputs/replaced/')) {
    return {
      title: 'Batch-Replaced Final Copy',
      desc: 'Generated after two-phase plan_token verification (source read-only)',
    };
  }
  if (item.href.startsWith('outputs/commented/')) {
    return {
      title: 'Annotated Contract Copy (Native Word Comments)',
      desc: 'Anchored via append_native_comments (source read-only)',
    };
  }
  if (item.href.includes('样板') || item.href.toLowerCase().includes('starter')) {
    return {
      title: 'Starter Style Template (Dual-Mode Anchors)',
      desc: 'Generated via build_starter_template_docx for format-only round-trip',
    };
  }
  return { title: item.title, desc: item.desc };
}

export interface UiText {
  docTitle: string;
  switchLangLabel: string;
  themeLight: string;
  themeDark: string;
  downloadSamples: string;
  heroEyebrowPython: string;
  heroEyebrowZeroPrivate: string;
  heroEyebrowRenderer: string;
  heroTitleLine1: string;
  heroTitleLine2: string;
  heroDescBefore: string;
  heroDescAfter: string;
  copy: string;
  copied: string;
  preview: string;
  sourceMd: string;
  viewToggleAria: string;
  tabsAria: string;
  statGenres: string;
  statDeps: string;
  statOoxml: string;
  statLicense: string;
  runtimeDeps: string;
  tabs: Record<TabId, string>;
  cards: Array<{ title: string; desc: string; code?: string; descAfter?: string }>;
  downloadsHeading: string;
  builtAtPrefix: string;
  downloadBtn: string;
  readmeHeading: string;
  readmeSourceBadge: string;
  readmeEnNote: string;
  genresHeading: string;
  genreCols: {
    key: string;
    label: string;
    font: string;
    bodyPt: string;
    lineSpacing: string;
    margins: string;
    toc: string;
    signature: string;
  };
  tocOn: string;
  tocOff: string;
  sigBorderless: string;
  sigStandard: string;
  markdownHeading: string;
  downloadComplaint: string;
  complaintCaptionBefore: string;
  complaintCaptionMiddle: string;
  complaintCaptionAfter: string;
  htmlHeading: string;
  downloadContract: string;
  contractCaptionBefore: string;
  contractCaptionMiddle: string;
  contractCaptionAfter: string;
  tableHeading: string;
  tableWidthBadge: string;
  tableDescBefore: string;
  tableDescMiddle: string;
  tableDescAfter: string;
  tableCols: { name: string; density: string; width: string; ratio: string };
  replaceHeading: string;
  downloadReplaced: string;
  replaceDryRunTitle: string;
  replaceApplyTitle: string;
  diffHeading: string;
  jumpToComments: string;
  riskHigh: string;
  riskMedium: string;
  riskLow: string;
  suggestedCountPrefix: string;
  suggestedCountSuffix: string;
  suggestedHeading: string;
  diffJsonCaption: string;
  commentsHeading: string;
  downloadCommented: string;
  commentsCliTitle: string;
  commentsJsonTitle: string;
  templateHeading: string;
  downloadTemplate: string;
  templateMode: string;
  templatePageSize: string;
  templateMargins: string;
  templateAnchors: string;
  templateStyleLayers: string;
  templateJsonTitle: string;
  inspectHeading: string;
  downloadJson: string;
  footerGeneratedBy: string;
  footerMdBy: string;
  sampleLangNote: string;
  inheritDefault: string;
}

export const UI_TEXT: Record<Locale, UiText> = {
  zh: {
    docTitle: 'tilo-docx-kit — Python Word / DOCX 生成、排版与质检工具包',
    switchLangLabel: 'EN',
    themeLight: '浅色主题',
    themeDark: '深色主题',
    downloadSamples: '下载真实样本',
    heroEyebrowPython: 'Python ≥ 3.12',
    heroEyebrowZeroPrivate: '零内部私有依赖',
    heroEyebrowRenderer: 'MD 渲染：@tilo-ui/content-kit',
    heroTitleLine1: '面向法律与正式文书的',
    heroTitleLine2: 'Word DOCX 排版与质检内核',
    heroDescBefore: '支持 Markdown / 富文本 HTML / TipTap JSON 直转高保真 ',
    heroDescAfter:
      '，内置 10 类法律文种预设、标准版式样板提取与套版覆盖、自适应表格列宽、两阶段批量替换、差异风险分级与原生 Word 批注追加。',
    copy: '复制',
    copied: '已复制',
    preview: '渲染预览',
    sourceMd: '原始 MD',
    viewToggleAria: '视图切换',
    tabsAria: '功能演示',
    statGenres: '法律文种版式预设',
    statDeps: '公网运行时依赖',
    statOoxml: '高风险 OOXML 保护项',
    statLicense: '开源许可协议',
    runtimeDeps: '运行时依赖：',
    tabs: {
      overview: '能力概览',
      readme: 'README 文档',
      genres: '文种预设',
      markdown: 'Markdown → DOCX',
      html: 'HTML 合并表格',
      table: '自适应列宽',
      replace: '两阶段替换',
      diff: '差异与风险分级',
      comments: '原生批注',
      template: '版式样板提取',
      inspect: '模板体检',
    },
    cards: [
      {
        title: '司法与正式文书排版',
        desc: '提供起诉状、上诉状、答辩状、合同、法律意见书、证据目录等 10 类预设，自动处理页边距、行距与签署区防孤行。',
      },
      {
        title: 'HTML / TipTap 无依赖直转',
        desc: '内置纯标准库 HTML → ProseMirror AST 解析器，支持 colspan / rowspan 合并与无框签署表，并可反向转回 HTML。',
      },
      {
        title: '自适应表格列宽',
        desc: '基于列内容密度计算比例并约束在版心宽度内，防止窄列折行过碎或宽列溢出页面。',
      },
      {
        title: '两阶段批量查找替换',
        desc: '先 Dry-Run 产出 ',
        code: 'plan_token',
        descAfter: ' 与风险扫描结果，再凭令牌生成替换副本；原件只读不变。',
      },
      {
        title: '差异风险分级与修订归并',
        desc: '自动对齐段落与表格单元格差异，按金额、期限、违约责任输出高/中/低风险统计与批注建议；未知修订元素即 Fail-Closed 阻断。',
      },
      {
        title: '原生批注、版式样板与体检',
        desc: '支持隔离副本精确锚定写入原生 Word 批注与 CLI 调用，提供标准版式样板双模式特征提取、套版覆盖及统一 ',
        code: 'WordJobResult',
        descAfter: ' 体检信封。',
      },
    ],
    downloadsHeading: '真实生成样本（本页构建时由 SDK 实时产出）',
    builtAtPrefix: '构建时间：',
    downloadBtn: '下载',
    readmeHeading: 'README.md 文档',
    readmeSourceBadge: '数据源：README.md',
    readmeEnNote: '',
    genresHeading: '10 类法律文种预设（直接读取自 genre_profiles.py）',
    genreCols: {
      key: '枚举键',
      label: '中文名称',
      font: '字体',
      bodyPt: '正文字号',
      lineSpacing: '行距',
      margins: '页边距（上/下/左/右）',
      toc: '目录',
      signature: '签署区',
    },
    tocOn: '默认开启',
    tocOff: '关闭',
    sigBorderless: '无框',
    sigStandard: '标准',
    markdownHeading: '司法公文 Markdown → DOCX（左侧 content-kit 预览，右侧真实 DOCX 还原）',
    downloadComplaint: '下载 complaint_judicial.docx',
    complaintCaptionBefore: '真实 ',
    complaintCaptionMiddle: ' 经 ',
    complaintCaptionAfter: ' 反解预览',
    htmlHeading: 'HTML 合并单元格与无框签署表 → DOCX',
    downloadContract: '下载 contract_merged_table.docx',
    contractCaptionBefore: '真实 ',
    contractCaptionMiddle: ' 经 ',
    contractCaptionAfter: ' 反解预览',
    tableHeading: '自适应表格列宽分配（真实算法输出）',
    tableWidthBadge: '版心宽度 6.27 in（A4）',
    tableDescBefore: '输入 4 列证据清单示例，由 ',
    tableDescMiddle: ' 与 ',
    tableDescAfter: ' 计算得到：',
    tableCols: { name: '列名', density: '内容密度分', width: '分配列宽', ratio: '占比' },
    replaceHeading: '两阶段批量查找替换（Dry-Run → Apply）',
    downloadReplaced: '下载替换后副本',
    replaceDryRunTitle: '阶段一：Dry-Run 输出（含 plan_token）',
    replaceApplyTitle: '阶段二：Apply 输出',
    diffHeading: '双文档差异对比与风险分级（原合同 vs 替换定稿副本）',
    jumpToComments: '查看写入原生批注结果',
    riskHigh: '高风险',
    riskMedium: '中风险',
    riskLow: '一般调整',
    suggestedCountPrefix: '自动识别建议批注：',
    suggestedCountSuffix: ' 条',
    suggestedHeading: '建议批注动作（suggested_comment_actions）',
    diffJsonCaption: '结构化差异结果',
    commentsHeading: '原生 Word 批注追加（支持 Python API 与 CLI）',
    downloadCommented: '下载已批注副本',
    commentsCliTitle: 'cli（docx-kit comments append）',
    commentsJsonTitle: 'WordJobResult JSON（comments_append）',
    templateHeading: '标准版式样板与双模式特征提取（template_style_profile）',
    downloadTemplate: '下载标准版式样板',
    templateMode: '提取模式',
    templatePageSize: '纸张尺寸',
    templateMargins: '页边距（上/下/左/右）',
    templateAnchors: '命中锚点 / 缺失',
    templateStyleLayers: '识别样式层级：',
    templateJsonTitle: 'extract_template_style_profile 输出 JSON',
    inspectHeading: '模板静态体检报告（WordJobResult）',
    downloadJson: '下载 JSON',
    footerGeneratedBy: '数据由',
    footerMdBy: 'Markdown 渲染由',
    sampleLangNote: '',
    inheritDefault: '继承默认',
  },
  en: {
    docTitle: 'tilo-docx-kit — Python Word / DOCX Generation, Layout & Inspection Toolkit',
    switchLangLabel: '中文',
    themeLight: 'Light',
    themeDark: 'Dark',
    downloadSamples: 'Download Samples',
    heroEyebrowPython: 'Python ≥ 3.12',
    heroEyebrowZeroPrivate: 'Zero private deps',
    heroEyebrowRenderer: 'MD renderer: @tilo-ui/content-kit',
    heroTitleLine1: 'Word DOCX Layout & Inspection',
    heroTitleLine2: 'for Legal and Formal Documents',
    heroDescBefore: 'Convert Markdown, rich HTML, or TipTap JSON into high-fidelity ',
    heroDescAfter:
      ' files with 10 legal document presets, starter template style extraction & override, adaptive column layout, two-phase batch replace, diff risk classification, and native Word comments.',
    copy: 'Copy',
    copied: 'Copied',
    preview: 'Preview',
    sourceMd: 'Raw MD',
    viewToggleAria: 'View mode',
    tabsAria: 'Feature demos',
    statGenres: 'Legal document presets',
    statDeps: 'Public runtime deps',
    statOoxml: 'OOXML safety guards',
    statLicense: 'Open-source license',
    runtimeDeps: 'Runtime deps: ',
    tabs: {
      overview: 'Overview',
      readme: 'README',
      genres: 'Presets',
      markdown: 'MD → DOCX',
      html: 'HTML Tables',
      table: 'Col Widths',
      replace: 'Batch Replace',
      diff: 'Diff & Risk',
      comments: 'Comments',
      template: 'Style Profile',
      inspect: 'Inspection',
    },
    cards: [
      {
        title: 'Legal & Formal Layouts',
        desc: '10 presets covering complaints, appeals, defenses, contracts, legal opinions, and evidence catalogs with tuned margins, line spacing, and signature keep-together.',
      },
      {
        title: 'Zero-Dep HTML / TipTap',
        desc: 'Built-in stdlib HTML → ProseMirror AST parser supporting colspan/rowspan merges, borderless signature tables, and round-trip DOCX → HTML conversion.',
      },
      {
        title: 'Adaptive Table Layout',
        desc: 'Computes proportional column widths from content density within the printable area to avoid narrow wrapping or page overflow.',
      },
      {
        title: 'Two-Phase Batch Replace',
        desc: 'Runs Dry-Run first to issue a ',
        code: 'plan_token',
        descAfter: ' and risk scan before writing a separate copy; source files stay read-only.',
      },
      {
        title: 'Diff Risk Grading & Revisions',
        desc: 'Aligns paragraph and table-cell diffs, grades high/medium/low risk on amounts, deadlines, and liability, emits comment suggestions, and fails closed on unknown revisions.',
      },
      {
        title: 'Comments, Templates & Inspection',
        desc: 'Appends anchored native Word comments via Python API or CLI, extracts & applies dual-mode starter style profiles, and emits a unified ',
        code: 'WordJobResult',
        descAfter: ' envelope.',
      },
    ],
    downloadsHeading: 'Real Generated Samples (built live by the SDK)',
    builtAtPrefix: 'Built at: ',
    downloadBtn: 'Download',
    readmeHeading: 'README.md',
    readmeSourceBadge: 'Source: README.md',
    readmeEnNote: 'Note: README.md is rendered verbatim from the repository source (Chinese).',
    genresHeading: '10 Legal Document Presets (read from genre_profiles.py)',
    genreCols: {
      key: 'Enum Key',
      label: 'Label',
      font: 'Font',
      bodyPt: 'Body Size',
      lineSpacing: 'Line Spacing',
      margins: 'Margins (T/B/L/R)',
      toc: 'TOC',
      signature: 'Signature',
    },
    tocOn: 'Enabled',
    tocOff: 'Off',
    sigBorderless: 'Borderless',
    sigStandard: 'Standard',
    markdownHeading: 'Judicial Markdown → DOCX (content-kit preview vs real DOCX round-trip)',
    downloadComplaint: 'Download complaint_judicial.docx',
    complaintCaptionBefore: 'Real ',
    complaintCaptionMiddle: ' parsed back via ',
    complaintCaptionAfter: '',
    htmlHeading: 'HTML Merged Cells & Borderless Signature Table → DOCX',
    downloadContract: 'Download contract_merged_table.docx',
    contractCaptionBefore: 'Real ',
    contractCaptionMiddle: ' parsed back via ',
    contractCaptionAfter: '',
    tableHeading: 'Adaptive Table Column Widths (live algorithm output)',
    tableWidthBadge: 'Printable width 6.27 in (A4)',
    tableDescBefore: 'Computed on a 4-column evidence table using ',
    tableDescMiddle: ' and ',
    tableDescAfter: ':',
    tableCols: { name: 'Column', density: 'Density Score', width: 'Allocated Width', ratio: 'Share' },
    replaceHeading: 'Two-Phase Batch Replace (Dry-Run → Apply)',
    downloadReplaced: 'Download replaced copy',
    replaceDryRunTitle: 'Phase 1: Dry-Run output (with plan_token)',
    replaceApplyTitle: 'Phase 2: Apply output',
    diffHeading: 'Document Diff & Risk Grading (original vs replaced copy)',
    jumpToComments: 'View native comments output',
    riskHigh: 'High risk',
    riskMedium: 'Medium risk',
    riskLow: 'Low risk',
    suggestedCountPrefix: 'Suggested comment actions: ',
    suggestedCountSuffix: '',
    suggestedHeading: 'Suggested Comment Actions (suggested_comment_actions)',
    diffJsonCaption: 'Structured diff envelope',
    commentsHeading: 'Native Word Comments (Python API & CLI)',
    downloadCommented: 'Download annotated copy',
    commentsCliTitle: 'cli (docx-kit comments append)',
    commentsJsonTitle: 'WordJobResult JSON (comments_append)',
    templateHeading: 'Starter Style Template & Dual-Mode Extraction (template_style_profile)',
    downloadTemplate: 'Download starter template',
    templateMode: 'Extraction Mode',
    templatePageSize: 'Page Size',
    templateMargins: 'Margins (T/B/L/R)',
    templateAnchors: 'Matched / Missing Anchors',
    templateStyleLayers: 'Detected style layers: ',
    templateJsonTitle: 'extract_template_style_profile JSON output',
    inspectHeading: 'Static Template Inspection Report (WordJobResult)',
    downloadJson: 'Download JSON',
    footerGeneratedBy: 'Data generated by',
    footerMdBy: 'Markdown rendered by',
    sampleLangNote: 'Artifact content below is generated directly from the Chinese legal demo fixture without altering SDK output.',
    inheritDefault: 'Default',
  },
};
