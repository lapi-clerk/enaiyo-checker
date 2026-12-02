// 判定の基準値（公式の作成規定・よくある質問と実アップロード検証にもとづく値。Python 版 checks/rules.py）

export const TEMPLATE_URL = "https://www.post.japanpost.jp/service/send/domestic/web/electronic-certified-mail/download.html";

export const MAX_PAGES = 5;

// 公式雛形の印（識別データ）。雛形にだけある、中身が空のリボン設定（Python 版 rules.py と同じ）。
// 雛形が改定されたら TEMPLATE_UI_XML を新しい雛形の customUI/customUI14.xml に差し替える。
export const TEMPLATE_UI_PART = "customUI/customUI14.xml";
export const TEMPLATE_UI_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility";
export const TEMPLATE_UI_XML =
  '<?xml version="1.0" encoding="utf-8" ?>\r\n' +
  "<!-- NMLA4150525SVerA.0.1 -->\r\n" +
  '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">\r\n' +
  "</customUI>"; // 雛形どおり、最後は改行なし（156 バイト）
export const MIN_FONT_PT = 10.5;
export const MAX_FONT_PT = 145;

// 公式Q&A「3MBを超過していないか」。1MB=1,000,000バイトか1,048,576バイトかは資料で確認できないため、
// 大きい方（3,145,728バイト）を超えたらエラー、小さい方（3,000,000バイト）を超えたら警告とする。
export const MAX_FILE_BYTES = 3 * 1024 * 1024;
export const NEAR_FILE_BYTES = 3_000_000;

export type Edge = "top" | "bottom" | "left" | "right";

// 余白の最小値（mm）。公式の作成規定は「以上」で定めている（並び順も Python 版と同じ）
export const MIN_MARGINS: Record<"portrait" | "landscape", [Edge, number][]> = {
  portrait: [["top", 15], ["left", 15], ["right", 15], ["bottom", 70]],
  landscape: [["top", 15], ["bottom", 15], ["right", 15], ["left", 70]],
};

export function minimumFor(kind: "portrait" | "landscape", edge: Edge): number {
  return MIN_MARGINS[kind].find(([e]) => e === edge)![1];
}

/**
 * 余白の最小値を Word 内部の単位（twip = 1/1440 インチ）にする。
 * e内容証明は誤差を許さずに判定する。公式雛形の 15mm は 851（15.011mm）で、850（14.994mm）は
 * 「余白が以下の規定値より小さくならないように設定してください」のエラーになった（実例）。
 */
export function minMarginTwips(mm: number): number {
  return Math.ceil((mm * 1440) / 25.4 - 1e-9);
}

// 公式Q&Aで指定されている4つのフォント（表記ゆれは normalizeFont で吸収）
export const ALLOWED_FONTS = new Set(["ms明朝", "msp明朝", "msゴシック", "mspゴシック", "msmincho", "mspmincho", "msgothic", "mspgothic"]);

// 雛形が英数字に割り当てている既定フォント。公式の4種類には含まれないが、雛形どおりなので情報表示にとどめる
export const TEMPLATE_LATIN_FONTS = new Set(["century", "arial"]);

export const MERGE_FIELD_KINDS = new Set(["MERGEFIELD", "NEXT", "NEXTIF", "MERGEREC", "MERGESEQ", "SKIPIF"]);

export const SCOPE_NOTE = "このツールは「かんたん差出し」「差出し」を対象にしています。";

export const MAX_FILE_NAME = 40; // 拡張子を除く・半角換算

export const TWIPS_PER_MM = 1440 / 25.4;

export const A4_TWIPS: [number, number] = [11906, 16838];
