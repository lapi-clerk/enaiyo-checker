// 使用可能文字（JIS第1・第2水準 = JIS X 0208）の判定と置き換え候補（Python 版 charset.py と同じ）。
// 判定そのものは、Python 版の結果を全文字について表にした charset-data.ts を引く。

import { CHARSET_DATA } from "./charset-data.ts";
import { codePoint, inRanges } from "./py.ts";

export const CHAR_OK = "ok"; // JIS X 0208（第1・第2水準と記号）。確実に使える
export const CHAR_X0213_SYMBOL = "x0213"; // 記号で、文書確認を通った実例があるもの・通る見込みが高いもの。警告
export const CHAR_SYMBOL_NG = "symbol_ng"; // 記号で、文書確認でエラーになった・なる見込みが高いもの。エラー
export const CHAR_NG = "ng"; // 第3・第4水準の漢字、半角カナ、絵文字、外字など

export type CharClass = typeof CHAR_OK | typeof CHAR_X0213_SYMBOL | typeof CHAR_SYMBOL_NG | typeof CHAR_NG;

const VERIFIED_OK = new Set<number>(CHARSET_DATA.verifiedOk);
const VERIFIED_NG = new Set<number>(CHARSET_DATA.verifiedNg);

export function charClass(ch: string): CharClass {
  const cp = codePoint(ch);
  if (inRanges(CHARSET_DATA.ok, cp)) return CHAR_OK;
  if (inRanges(CHARSET_DATA.x0213, cp)) return CHAR_X0213_SYMBOL;
  if (inRanges(CHARSET_DATA.symbolNg, cp)) return CHAR_SYMBOL_NG;
  return CHAR_NG;
}

/** 記号の判定の根拠（表示用） */
export function symbolEvidence(ch: string): string {
  const cp = codePoint(ch);
  if (VERIFIED_OK.has(cp)) return "文書確認を通った実例あり";
  if (VERIFIED_NG.has(cp)) return "実例でエラー";
  if (charClass(ch) === CHAR_SYMBOL_NG) return "未検証。同じ種類の記号は実例でエラー";
  return "未検証。同じ種類の記号は文書確認を通った実例あり";
}

export function isAllowedChar(ch: string): boolean {
  return charClass(ch) === CHAR_OK;
}

const CONTROL = /^[\p{Cc}\p{Cf}]$/u;
const SPACE_SEP = /^\p{Zs}$/u;
const INVISIBLE = /^[\p{Cc}\p{Cf}\p{Zs}\p{Co}]$/u;

/** [種類, "U+XXXX", 見える文字（見えない文字は空）] */
export function describeChar(ch: string): [string, string, string] {
  const code = codePoint(ch);
  let kind: string;
  if (0xff61 <= code && code <= 0xff9f) kind = "半角カタカナ";
  else if ((0xe000 <= code && code <= 0xf8ff) || code >= 0xf0000) kind = "外字";
  else if (code < 0x20 || CONTROL.test(ch)) kind = "制御文字・見えない文字";
  else if (SPACE_SEP.test(ch)) kind = "特殊な空白";
  else if (code >= 0x10000) kind = "絵文字・拡張文字";
  else if (charClass(ch) === CHAR_SYMBOL_NG) kind = "記号（" + symbolEvidence(ch) + "）";
  else kind = "環境依存文字・JIS第1/第2水準外";
  const hex = code.toString(16).toUpperCase().padStart(4, "0");
  const visible = INVISIBLE.test(ch) ? "" : ch;
  return [kind, `U+${hex}`, visible];
}

/** 自動修正で置き換える文字（Python 版と同じ表） */
export const REPLACEMENTS = new Map<string, string>(CHARSET_DATA.replacements as unknown as [string, string][]);

/** 自動では置き換えないが、代わりの字として案内する異体字 */
export const VARIANT_HINTS = new Map<string, string>(CHARSET_DATA.variantHints as unknown as [string, string][]);

export function canReplace(ch: string): boolean {
  return REPLACEMENTS.has(ch);
}

/**
 * 置き換え可能な文字を置き換える（Python 版 replace_chars）。戻り値: [新しい文字列, {元の文字: 回数}]
 * 半角カナは置き換えない（そのままで文書確認を通るため。checks/text.ts の isHalfKana）。
 * includeSymbols=false のときは、JIS X 0213 の記号（①・㈱ など）は残す。
 * includeVariants=true のときは、異体字（髙・﨑・𠮷 など。VARIANT_HINTS）も一般的な字に置き換える（β）。
 * includeCircled=true のときは、使える丸数字（①〜㉑）も (1) の形に置き換える（needsCircledSeries）。
 */
/** 丸数字（①〜⑳・㉑〜㊿・⓪）。㉒ 以上と ⓪ は使用できない文字、①〜㉑ は使える（実例あり） */
export const CIRCLED_NUMBERS = new Set<string>([
  ...Array.from({ length: 20 }, (_, i) => String.fromCodePoint(0x2460 + i)),
  ...Array.from({ length: 15 }, (_, i) => String.fromCodePoint(0x3251 + i)),
  ...Array.from({ length: 15 }, (_, i) => String.fromCodePoint(0x32b1 + i)),
  "⓪",
]);

export function isNgCircled(ch: string): boolean {
  return CIRCLED_NUMBERS.has(ch) && charClass(ch) !== CHAR_X0213_SYMBOL;
}

/**
 * 使用できない丸数字（㉒ 以上・⓪）があるか。あれば修正版で ①〜㉑ も (1) の形にそろえる
 * （番号の書き方が混ざらないように。⑳ までしかない文書では丸数字をそのまま残す）
 */
export function needsCircledSeries(texts: Iterable<string>): boolean {
  for (const t of texts) for (const ch of t) if (isNgCircled(ch)) return true;
  return false;
}

export function replaceChars(
  text: string, includeSymbols = true, includeVariants = false, includeCircled = false,
): [string, Map<string, number>] {
  const counts = new Map<string, number>();
  let out = "";
  for (const ch of text) {
    const repl = REPLACEMENTS.get(ch);
    if (repl !== undefined && (includeSymbols || charClass(ch) !== CHAR_X0213_SYMBOL ||
      (includeCircled && CIRCLED_NUMBERS.has(ch)))) {
      counts.set(ch, (counts.get(ch) ?? 0) + 1);
      out += repl;
    } else if (includeVariants && VARIANT_HINTS.has(ch)) {
      counts.set(ch, (counts.get(ch) ?? 0) + 1);
      out += VARIANT_HINTS.get(ch);
    } else {
      out += ch;
    }
  }
  return [out, counts];
}
