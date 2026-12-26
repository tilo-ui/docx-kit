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

export interface DemoData {
  version: string;
  built_at: string;
  readme_md: string;
  sample_complaint_md: string;
  sample_contract_html: string;
  complaint_html: string;
  contract_preview_html: string;
  inspect_json: string;
  replace_dry_run_json: string;
  replace_apply_json: string;
  diff_md: string;
  diff_json: string;
  colwidth_items: ColWidthItem[];
  genres: GenreItem[];
  downloads: DownloadItem[];
  snippets: {
    markdown: string;
    html: string;
    replace: string;
    diff: string;
    inspect: string;
  };
}
