// 自動修正の選択肢（どの修正を行うか・文字の均等割り付けの直し方）。Python 版 fixer/options.py と同じ

import type { Report } from "../model.ts";

/** 各修正の ON/OFF（並び順は画面の表示順。Python 版の FixOptions と同じ） */
export const FIX_DEFAULTS = {
  revisions: true, // 変更履歴をすべて反映し、記録をオフ
  comments: true, // コメントを削除
  hyperlinks: true, // ハイパーリンクを解除（文字は残す）
  fields: true, // フィールドを通常の文字に変換
  content_controls: true, // コンテンツコントロールの枠を外す
  hidden_text: true, // 隠し文字を削除
  distribute: true, // 均等割り付けを解除
  char_spacing: true, // 文字幅・文字間隔を標準に
  east_asian_layout: true, // ルビ・縦中横・組み文字を解除
  special_hyphens: true, // 特殊なハイフンを通常の文字に
  chars: true, // 環境依存文字を置き換え
  decorations: true, // 下線・取り消し線などの装飾を解除（太字・斜体は残す）
  colors: true, // 文字の色・蛍光ペンを解除
  fonts: false, // 日本語のフォントを MS明朝/MSゴシック に変更（見た目が変わるので初期状態オフ）
  merge_fields: false, // 差込フィールドを文字に変換（表示中の値が正しいとは限らないので初期状態オフ）
  margins: true, // 余白を規定の最小値まで広げる（足りない分だけ）
  symbols: false, // JIS X 0213 の記号（①・㈱ など）も置き換える（文書確認を通った実例があるので初期状態オフ）
  variants: false, // β：異体字（髙・﨑・𠮷 など）を一般的な字に置き換える（氏名・地名が変わるので初期状態オフ）
  template_mark: true, // 公式雛形の印（識別データ）を足す
};

export type FixKey = keyof typeof FIX_DEFAULTS;
export type FixOptions = Record<FixKey, boolean>;

export const FIX_KEYS = Object.keys(FIX_DEFAULTS) as FixKey[];

export function fixOptions(init: Partial<FixOptions> = {}): FixOptions {
  return { ...FIX_DEFAULTS, ...init };
}

export const FIX_LABELS: Record<FixKey, string> = {
  revisions: "変更履歴をすべて反映",
  comments: "コメントを削除",
  hyperlinks: "ハイパーリンクを解除（文字は残す。リンクの名残の色・下線の指定も外す）",
  fields: "フィールドを通常の文字に変換",
  content_controls: "入力枠（コンテンツコントロール）を外す",
  hidden_text: "隠し文字を削除",
  distribute: "段落の均等割り付けを「両端揃え」に変更",
  char_spacing: "文字幅・文字間隔を標準に戻す",
  east_asian_layout: "ルビ・縦中横・組み文字を解除",
  special_hyphens: "特殊なハイフンを通常の「-」に",
  chars: "使用できない文字を置き換え（㎥ → 立方メートルなど）",
  decorations: "文字の装飾を解除（下線・取り消し線・蛍光ペン・網かけなど。太字・斜体は残す）",
  colors: "文字の色・上付き/下付きを解除",
  fonts: "日本語のフォントを「ＭＳ 明朝」「ＭＳ ゴシック」に変更（見た目が変わります）",
  merge_fields: "差込フィールドを、いま表示されている文字に変換",
  margins: "余白を規定の最小値まで広げる（足りない分だけ）",
  symbols: "記号を一般的な表記に置き換え（① → (1)、㈱ →（株）など）",
  variants: "β：異体字を一般的な字に置き換え（髙 → 高、﨑 → 崎、𠮷 → 吉 など。氏名・地名の字が変わります）",
  template_mark: "公式雛形の印（識別データ）を足す（本文・書式は変えません）",
};

/** 初期状態をオフにしている理由（修正画面に表示する） */
export const FIX_NOTES: Partial<Record<FixKey, string>> = {
  fonts: "文字の幅や行の折り返しが変わり、ページ数が増えることがあります。",
  merge_fields: "表示されている文字が正しい差込データとは限りません。変換後の内容を必ず確認してください。",
  symbols: "「①」は実アップロード検証で文書確認を通りました。表示に問題がなければ置き換えは不要です。",
  variants: "試験的な機能（β）です。相手方や本人の氏名・地名の字が変わります。表記を変えてよいか確かめてから選び、" +
    "置き換えた字を修正版で必ず確認してください。",
};

/** 判定項目 ID → それを直す修正項目 */
export const FINDING_TO_OPTION: Record<string, FixKey> = {
  REVISIONS: "revisions", TRACK_CHANGES_ON: "revisions", COMMENTS: "comments",
  HYPERLINK: "hyperlinks", LINK_FORMAT_LEFT: "hyperlinks", FIELD: "fields", CONTENT_CONTROL: "content_controls",
  HIDDEN_TEXT: "hidden_text", CHAR_SPACING: "char_spacing",
  EAST_ASIAN_LAYOUT: "east_asian_layout", SPECIAL_HYPHEN: "special_hyphens", CHARS_NOT_JIS: "chars",
  TEMPLATE_MARK: "template_mark",
  DECORATION: "decorations", DECORATION_SOFT: "colors", FONT_EASTASIA: "fonts",
  MERGE_FIELD: "merge_fields", MARGIN_MIN: "margins",
  CHARS_X0213: "symbols", CIRCLED_SERIES: "chars", CHARS_VARIANT: "variants", DISTRIBUTE_PARAGRAPH: "distribute", CHAR_SCALE: "char_spacing",
};

/** レポートで見つかった項目に対応する修正項目（表示順） */
export function optionsFor(report: Report): FixKey[] {
  const found = new Set<FixKey>();
  for (const f of report.findings) {
    if (f.auto_fixable && f.id in FINDING_TO_OPTION) found.add(FINDING_TO_OPTION[f.id]);
  }
  return FIX_KEYS.filter((k) => found.has(k));
}

// 文字の均等割り付け（部分均等割り付け）の直し方。配置が変わるため、利用者に明示的に選んでもらう
export const FIT_TEXT_SPACES = "spaces"; // 全角スペースで幅をそろえて置き換える（配置をできるだけ保つ）
export const FIT_TEXT_REMOVE = "remove"; // 均等割り付けを外すだけ（文字が詰まり、配置が変わる）
export const FIT_TEXT_MANUAL = "manual"; // 自動では直さない（Word で手作業）
export type FitTextMode = typeof FIT_TEXT_SPACES | typeof FIT_TEXT_REMOVE | typeof FIT_TEXT_MANUAL;

export const FIT_TEXT_MODES: [FitTextMode, string][] = [
  [FIT_TEXT_SPACES, "全角スペースで幅をそろえて置き換える（配置をできるだけ保つ）"],
  [FIT_TEXT_REMOVE, "均等割り付けを外すだけ（文字が詰まり、配置が変わります）"],
  [FIT_TEXT_MANUAL, "自動では直さない（Word で手作業で直す）"],
];
