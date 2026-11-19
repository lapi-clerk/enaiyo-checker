// Python 版と同じ結果を出すための小さな部品（文字列・数値の扱いを Python に合わせる）。
//
// JavaScript の文字列は UTF-16 の単位で数えるが、Python は 1 文字（符号位置）ずつ数える。
// 絵文字などで長さ・位置がずれないよう、文字単位の処理はここの関数を通す。

import { CHARSET_DATA } from "./charset-data.ts";

/** 文字（符号位置）ごとに分けた配列 */
export function chars(s: string): string[] {
  return Array.from(s);
}

export function pyLen(s: string): number {
  let n = 0;
  for (const _ of s) n++;
  return n;
}

export function codePoint(ch: string): number {
  return ch.codePointAt(0)!;
}

// ---- 範囲表の検索 ----------------------------------------------------------

/** [開始, 終了, 開始, 終了, …]（昇順・終了を含む）の中に cp があるか */
export function inRanges(table: readonly number[], cp: number): boolean {
  let lo = 0;
  let hi = table.length / 2 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const start = table[mid * 2];
    const end = table[mid * 2 + 1];
    if (cp < start) hi = mid - 1;
    else if (cp > end) lo = mid + 1;
    else return true;
  }
  return false;
}

const SPACE = new Set<number>(CHARSET_DATA.space);

/** str.isspace()（1 文字） */
export function isSpace(ch: string): boolean {
  return SPACE.has(codePoint(ch));
}

/** str.strip()（引数なし） */
export function strip(s: string): string {
  const a = chars(s);
  let i = 0;
  let j = a.length;
  while (i < j && isSpace(a[i])) i++;
  while (j > i && isSpace(a[j - 1])) j--;
  return a.slice(i, j).join("");
}

/** str.split()（引数なし：空白で区切り、空の要素は出さない） */
export function splitWs(s: string): string[] {
  const out: string[] = [];
  let cur = "";
  for (const ch of s) {
    if (isSpace(ch)) {
      if (cur) out.push(cur);
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur) out.push(cur);
  return out;
}

/** unicodedata.east_asian_width(ch) が F・W・A のどれか */
export function isEawFWA(ch: string): boolean {
  return inRanges(CHARSET_DATA.eawFWA, codePoint(ch));
}

/** unicodedata.east_asian_width(ch) が H */
export function isEawH(ch: string): boolean {
  return inRanges(CHARSET_DATA.eawH, codePoint(ch));
}

/** str.isdigit()（数字だけで 1 文字以上） */
export function isDigitStr(s: string): boolean {
  return s.length > 0 && /^\p{Nd}+$/u.test(s);
}

/** Python の文字列の大小（符号位置の順） */
export function cmpStr(a: string, b: string): number {
  const x = chars(a);
  const y = chars(b);
  const n = Math.min(x.length, y.length);
  for (let i = 0; i < n; i++) {
    const d = codePoint(x[i]) - codePoint(y[i]);
    if (d !== 0) return d;
  }
  return x.length - y.length;
}

export function sortedStr(items: Iterable<string>): string[] {
  return Array.from(items).sort(cmpStr);
}

// ---- 数値の読み取り（int() / float()） --------------------------------------

export class PyValueError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ValueError";
  }
}

function nfkcDigits(s: string): string {
  // Python の int() は全角数字なども受け付ける
  return s.replace(/\p{Nd}/gu, (d) => String(Number.parseInt(d.normalize("NFKC"), 10)));
}

/** int(value)。数字でない・値がないときは例外 */
export function pyInt(value: string | null | undefined): number {
  if (value === null || value === undefined) {
    throw new TypeError("int() argument must be a string, not 'NoneType'");
  }
  const s = strip(value);
  if (!/^[+-]?\p{Nd}+(?:_\p{Nd}+)*$/u.test(s)) {
    throw new PyValueError(`invalid literal for int() with base 10: '${value}'`);
  }
  return Number.parseInt(nfkcDigits(s.replace(/_/g, "")), 10);
}

/** float(value) */
export function pyFloat(value: string): number {
  const s = strip(value);
  const lower = s.toLowerCase();
  const special = /^([+-]?)(inf|infinity|nan)$/.exec(lower);
  if (special) {
    if (special[2] === "nan") return Number.NaN;
    return special[1] === "-" ? -Infinity : Infinity;
  }
  const d = "\\p{Nd}+(?:_\\p{Nd}+)*";
  const re = new RegExp(`^[+-]?(?:${d}(?:\\.(?:${d})?)?|\\.${d})(?:[eE][+-]?${d})?$`, "u");
  if (!re.test(s)) throw new PyValueError(`could not convert string to float: '${value}'`);
  return Number.parseFloat(nfkcDigits(s.replace(/_/g, "")));
}

// ---- 数値の書式（f"{x:.2f}" など） ------------------------------------------

/** 2 進の値を正確に 10 進で書いた文字列（符号なし）。小数点以下の桁は最大 100 */
function exactDecimal(x: number): string {
  return Math.abs(x).toFixed(100).replace(/0+$/, "").replace(/\.$/, "");
}

/**
 * f"{x:.{digits}f}"。Python は値を正確に丸める（ちょうど半分のときは偶数へ）。
 * JavaScript の toFixed はちょうど半分のとき大きい方へ丸めるので、その場合だけ直す。
 */
export function fmtFixed(x: number, digits: number): string {
  if (!Number.isFinite(x)) return Number.isNaN(x) ? "nan" : x > 0 ? "inf" : "-inf";
  const exact = exactDecimal(x);
  const [intPart, frac = ""] = exact.split(".");
  if (frac.length > digits && frac[digits] === "5" && /^0*$/.test(frac.slice(digits + 1))) {
    // ちょうど半分：最後の桁が偶数なら切り捨て
    const kept = intPart + (digits ? "." + frac.slice(0, digits) : "");
    const lastDigit = Number(digits ? frac[digits - 1] : intPart[intPart.length - 1]);
    if (lastDigit % 2 === 0) return (x < 0 ? "-" : "") + kept;
  }
  // Python は負の値を丸めて 0 になっても符号を残す（-0.001 → "-0.00"）。toFixed も同じだが、
  // -0 そのものだけは toFixed が符号を落とすので付け直す
  return (Object.is(x, -0) ? "-" : "") + x.toFixed(digits);
}

/** f"{x:g}"（有効 6 桁・末尾の 0 を省く） */
export function fmtG(x: number): string {
  if (!Number.isFinite(x)) return Number.isNaN(x) ? "nan" : x > 0 ? "inf" : "-inf";
  if (x === 0) return Object.is(x, -0) ? "-0" : "0";
  const p = 6;
  // 指数（丸めたあとの値で決める）
  const expStr = x.toExponential(p - 1); // 例 "1.05000e+1"
  const exp = Number.parseInt(expStr.split("e")[1], 10);
  if (exp < -4 || exp >= p) {
    let [mant, e] = expStr.split("e");
    mant = mant.replace(/\.?0+$/, "");
    const en = Number.parseInt(e, 10);
    const sign = en < 0 ? "-" : "+";
    const abs = Math.abs(en);
    return `${mant}e${sign}${abs < 10 ? "0" + abs : abs}`;
  }
  const s = fmtFixed(x, Math.max(0, p - 1 - exp));
  return s.includes(".") ? s.replace(/\.?0+$/, "") : s;
}

/** f"{x:+g}" */
export function fmtPlusG(x: number): string {
  const s = fmtG(x);
  return s.startsWith("-") ? s : "+" + s;
}

/** f"{n:,}"（整数） */
export function fmtThousands(n: number): string {
  const neg = n < 0;
  const digits = String(Math.abs(Math.trunc(n)));
  return (neg ? "-" : "") + digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

/** 数値を Python の str() / f"{x}" と同じ形にする（float は小数点を付ける） */
export function pyNumStr(x: number, isFloat: boolean): string {
  if (!isFloat) return String(x);
  if (Number.isInteger(x) && Math.abs(x) < 1e16) return `${x}.0`;
  return String(x);
}
