export interface GenreItem {
  key: string;
  label: string;
  font: string;
  body_pt: string;
  line_spacing: string;
  margins: string;
  include_toc: boolean;
  borderless_signature: boolean;
}

export interface ColWidthItem {
  header: string;
  density: number;
  width_in: number;
  ratio_pct: number;
  color: string;
}

export interface DownloadItem {
  title: string;
  desc: string;
  href: string;
  size: string;
}

export interface DiffRiskCounts {
  high: number;
  medium: number;
  low: number;
}

export interface SuggestedCommentAction {
  op: string;
  target_text: string;
  comment: string;
}

export interface TemplateProfileSummary {
  extraction_mode: string;
  is_starter_template: boolean;
  schema_version: string;
  page_size: string;
  margins: string;
  matched_anchor_count: number;
  missing_anchor_count: number;
  style_keys: string[];
}

export interface DemoData {
  version: string;
  built_at: string;
  readme_md: string;
  readme_en_md: string;
  sample_complaint_md: string;
  sample_contract_html: string;
  complaint_html: string;
  contract_preview_html: string;
  inspect_json: string;
  replace_dry_run_json: string;
  replace_apply_json: string;
  diff_md: string;
  diff_json: string;
  diff_risk_counts: DiffRiskCounts;
  diff_suggested_actions: SuggestedCommentAction[];
  comments_json: string;
  commented_href: string;
  template_href: string;
  template_profile_json: string;
  template_profile_summary: TemplateProfileSummary;
  colwidth_items: ColWidthItem[];
  genres: GenreItem[];
  downloads: DownloadItem[];
  snippets: {
    markdown: string;
    html: string;
    replace: string;
    diff: string;
    comments: string;
    comments_cli: string;
    template: string;
    inspect: string;
  };
}
