// 文字・フォント・文字サイズの検査（Python 版 checks/text.py）

import {
  canReplace, CHAR_OK, CHAR_X0213_SYMBOL, charClass, CIRCLED_NUMBERS, describeChar, isNgCircled, REPLACEMENTS,
  symbolEvidence, VARIANT_HINTS,
} from "../charset.ts";
import { areaOf, around, iterTag, NS, paragraphText, q, runText, shorten } from "../docx.ts";
import { Finding, Location, Report } from "../model.ts";
import { chars, codePoint, fmtG, isSpace, strip } from "../py.ts";
import { Element } from "../xml.ts";
import { CheckContext, fontSlot, normalizeFont } from "./context.ts";
import { ALLOWED_FONTS, MAX_FONT_PT, MIN_FONT_PT, TEMPLATE_LATIN_FONTS, TEMPLATE_URL } from "./rules.ts";

type Bucket = Map<string, [number, Location[]]>;

function entryOf(bucket: Bucket, key: string): [number, Location[]] {
  let e = bucket.get(key);
  if (!e) {
    e = [0, []];
    bucket.set(key, e);
  }
  return e;
}

function bucketLocations(bucket: Bucket): Location[] {
  return Array.from(bucket.values()).flatMap(([, locs]) => locs);
}

function bucketCount(bucket: Bucket): number {
  let n = 0;
  for (const [c] of bucket.values()) n += c;
  return n;
}

/**
 * 公式Q&Aの指定フォント（MS明朝・MS P明朝・MSゴシック・MS Pゴシック）以外を検出する。
 * 実際に文字が入っている部分だけを、スタイル・テーマから引き継いだフォントも含めて調べる。
 */
export function check_fonts(report: Report, ctx: CheckContext): void {
  const east: Bucket = new Map();
  const latin: Bucket = new Map();
  const templateLatin: Bucket = new Map();
  for (const [part, r] of ctx.runs()) {
    const text = runText(r);
    if (!strip(text)) continue;
    const hintEl = r.find("w:rPr/w:rFonts", NS);
    const hint = hintEl !== null ? hintEl.get(q("w:hint")) : null;
    const slots = new Set<string>();
    for (const ch of text) if (!isSpace(ch)) slots.add(fontSlot(ch, hint));
    for (const slot of slots) {
      const name = ctx.styles.fontName(r, slot);
      if (!name || ALLOWED_FONTS.has(normalizeFont(name))) continue;
      let bucket: Bucket;
      if (slot === "eastAsia") bucket = east;
      else if (TEMPLATE_LATIN_FONTS.has(normalizeFont(name))) bucket = templateLatin;
      else bucket = latin;
      const entry = entryOf(bucket, name);
      entry[0] += 1;
      if (entry[1].length < 3) entry[1].push(ctx.location(part, r, shorten(text, 30), name));
    }
  }

  if (east.size) {
    // 実アップロード検証：日本語を游ゴシックにした文書は文書確認を通った。公式Q&Aの指定はあるため警告とする
    const f = report.add(new Finding(
      "FONT_EASTASIA", "warning", `指定外のフォントの文字があります（${Array.from(east.keys()).join("、")}）`,
      "日本郵便のよくある質問では、フォントは「ＭＳ 明朝」「ＭＳ Ｐ明朝」「ＭＳ ゴシック」「ＭＳ Ｐゴシック」の" +
        "4つを使うよう案内されています。実アップロード検証では游ゴシックの文書も文書確認を通りましたが、" +
        "印刷時に別のフォントに置き換わる可能性があります。「文書確認」画面の表示を確認してください。",
      ["Ctrl+A で全選択 → Ctrl+D → 「日本語用のフォント」を「ＭＳ 明朝」にする",
        "または雛形ファイルに本文を「テキストのみ保持」（Ctrl+Shift+V）で貼り付ける", `雛形：${TEMPLATE_URL}`],
    ));
    f.locations = bucketLocations(east);
    f.count = bucketCount(east);
    f.auto_fixable = true;
  }
  if (latin.size) {
    report.add(new Finding(
      "FONT_LATIN", "warning", `英数字に指定外のフォントが使われています（${Array.from(latin.keys()).join("、")}）`,
      "公式の4フォントにも、雛形の既定（Century・Arial）にも当てはまりません。" +
        "英数字のフォントでエラーになるかは確認できていないため、警告として表示しています。",
      ["Ctrl+A で全選択 → Ctrl+D → 「英数字用のフォント」を「（日本語用と同じフォント）」または「Century」にする"],
    )).locations = bucketLocations(latin);
  }
  if (templateLatin.size) {
    report.add(new Finding(
      "FONT_LATIN_TEMPLATE", "info",
      `英数字のフォント：${Array.from(templateLatin.keys()).join("、")}（雛形の既定。公式の4フォントには含まれません）`,
    ));
  }
}

function inRuby(r: Element): boolean {
  const RT = q("w:rt");
  for (const a of r.iterancestors()) if (a.tag === RT) return true;
  return false;
}

export function check_font_size(report: Report, ctx: CheckContext): void {
  const small = new Map<number, number>();
  const large = new Map<number, number>();
  const locs: Location[] = [];
  const largeLocs: Location[] = [];
  for (const [part, r] of ctx.runs()) {
    const text = runText(r);
    if (!strip(text) || inRuby(r)) continue; // ルビ文字は小さくて当然なので対象外
    const size = ctx.styles.fontSizePt(r);
    if (size < MIN_FONT_PT) {
      small.set(size, (small.get(size) ?? 0) + 1);
      if (locs.length < 30) locs.push(ctx.location(part, r, shorten(text, 30), `${fmtG(size)}pt`));
    } else if (size > MAX_FONT_PT) {
      large.set(size, (large.get(size) ?? 0) + 1);
      if (largeLocs.length < 30) largeLocs.push(ctx.location(part, r, shorten(text, 30), `${fmtG(size)}pt`));
    }
  }
  const sum = (m: Map<number, number>) => Array.from(m.values()).reduce((a, b) => a + b, 0);
  const sizes = (m: Map<number, number>) => Array.from(m.keys()).sort((a, b) => a - b).map((s) => `${fmtG(s)}pt`).join("、");
  if (large.size) {
    const f = report.add(new Finding(
      "FONT_SIZE_LARGE", "error", `${MAX_FONT_PT}pt を超える文字があります（${sizes(large)}）`,
      `文字サイズは ${MIN_FONT_PT}pt 以上 ${MAX_FONT_PT}pt 以下にする必要があります。`,
      [`該当の文字を選択し、フォントサイズを ${MAX_FONT_PT} 以下にする`],
    ));
    f.locations = largeLocs;
    f.count = sum(large);
  }
  if (small.size) {
    const f = report.add(new Finding(
      "FONT_SIZE", "error", `${MIN_FONT_PT}pt 未満の文字があります（${sizes(small)}）`,
      "文字サイズは 10.5pt 以上にする必要があります。",
      ["Ctrl+A で全選択し、フォントサイズを 10.5 以上にする"],
    ));
    f.locations = locs;
    f.count = sum(small);
  }
}

/**
 * 本文の半角カタカナは検査しない。操作説明書は「半角カナは入力不可」とするが、半角カナを含む文書が
 * 文書確認を通り、そのまま差し出せた（2026-11-26 ほかの実際の差出し）。ファイル名の検査は別（file.ts）
 */
function isHalfKana(ch: string): boolean {
  const cp = codePoint(ch);
  return 0xff61 <= cp && cp <= 0xff9f;
}

export function check_characters(report: Report, ctx: CheckContext): void {
  const found: Bucket = new Map(); // 使用できない文字
  const symbols: Bucket = new Map(); // JIS X 0213 の記号
  for (const [part, p] of ctx.paragraphs()) {
    const text = chars(paragraphText(p));
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      const kind = charClass(ch);
      if (kind === CHAR_OK || isHalfKana(ch)) continue;
      const entry = entryOf(kind === CHAR_X0213_SYMBOL ? symbols : found, ch);
      entry[0] += 1;
      if (entry[1].length < 3) entry[1].push(new Location(areaOf(p, part.area), around(text, i)));
    }
  }
  reportX0213Symbols(report, symbols);
  reportCircledSeries(report, symbols, found);
  const variants: Bucket = new Map();
  for (const [c, entry] of Array.from(found)) {
    if (VARIANT_HINTS.has(c)) {
      variants.set(c, entry);
      found.delete(c);
    }
  }
  reportVariants(report, variants);
  if (!found.size) return;

  const fixable = (c: string) => canReplace(c);
  const autoKinds = Array.from(found.keys()).filter(fixable);
  const manualKinds = Array.from(found.keys()).filter((c) => !fixable(c));
  const lines: string[] = [];
  const locs: Location[] = [];
  // 手作業が必要な文字を先に並べる
  for (const ch of [...manualKinds, ...autoKinds]) {
    const [count, chLocs] = found.get(ch)!;
    const [kind, code, visible] = describeChar(ch);
    const label = visible ? `「${visible}」` : "";
    const repl = REPLACEMENTS.get(ch);
    if (repl !== undefined) {
      const hint = strip(repl) ? ` → 「${repl}」に置換` : " → 削除/通常の空白に置換";
      lines.push(`［自動］${label}${code} ${kind} ×${count}${hint}`);
    } else {
      const variant = VARIANT_HINTS.get(ch);
      const hint = variant ? ` → 候補「${variant}」（氏名・地名は本人表記を確認）` : "";
      lines.push(`［手作業］${label}${code} ${kind} ×${count}${hint}`);
    }
    for (const loc of chLocs) {
      loc.detail = `${visible || code}`;
      locs.push(loc);
    }
  }
  let title = `使用できない文字が ${found.size} 種類あります`;
  if (autoKinds.length && manualKinds.length) title += `（自動修正 ${autoKinds.length} 種類／手作業 ${manualKinds.length} 種類）`;
  else if (manualKinds.length) title += "（手作業で修正）";
  const f = report.add(new Finding(
    "CHARS_NOT_JIS", "error", title,
    "JIS第1・第2水準以外の文字（第3・第4水準の漢字や異体字・外字・絵文字など）は使用できません。" +
      "記号は、㉒〜㊱・㊿・⓪・㋿・㍿・㎥ などが実際に「規定外の文字コードが存在します。」のエラーになりました" +
      "（Windows の文字コードにない記号は、検証した21文字のうち20文字がエラー）。\n" +
      lines.join("\n"),
    ["［手作業］の文字は、Wordで Ctrl+F で探して一般的な字や別の言い方に書き換える",
      "［自動］の文字は「修正版を作成」で置き換えられる（例：㎥ → 立方メートル）"],
  ));
  f.locations = locs;
  f.sensitive = true;
  f.count = bucketCount(found);
  f.auto_fixable = autoKinds.length > 0;
  f.partial_fix = autoKinds.length > 0 && manualKinds.length > 0;
}

/**
 * 使用できない丸数字（㉒ 以上・⓪）と、使える丸数字（①〜㉑）が両方あるとき。番号の書き方がそろうよう、
 * 修正版では ①〜㉑ も (1) の形に置き換えることを知らせる（⑳ までしかない文書では丸数字をそのまま残す）
 */
function reportCircledSeries(report: Report, symbols: Bucket, found: Bucket): void {
  const ng = Array.from(found.keys()).filter(isNgCircled);
  const ok = Array.from(symbols.keys()).filter((c) => CIRCLED_NUMBERS.has(c));
  if (!ng.length || !ok.length) return;
  const f = report.add(new Finding(
    "CIRCLED_SERIES", "warning", "㉒ 以上の丸数字があるため、①〜㉑ も (1) の形にそろえます",
    `㉒ 以上の丸数字（${ng.join("・")}）は使用できないため、修正版では (22) の形に置き換えます。` +
      `番号の書き方がそろうよう、①〜㉑（${ok.join("・")}）も (1) の形に置き換えます。` +
      "⑳ までしかない文書では、丸数字はそのまま残します。",
    ["「修正版を作成」の「使用できない文字を置き換え」でまとめて置き換える",
      "Word で直す場合は、丸数字をすべて (1) の形に書き換える"],
    { sensitive: true },
  ));
  f.locations = ok.flatMap((c) => symbols.get(c)![1]).slice(0, 3);
  f.count = ok.reduce((n, c) => n + symbols.get(c)![0], 0);
  f.auto_fixable = true;
}

/**
 * 一般的な字の候補がある異体字（髙 → 高、﨑 → 崎、𠮷 → 吉 など）。使用できない文字なのでエラー。
 * 氏名・地名に多く、置き換えると相手方・本人の表記が変わるため、自動修正は β（初期状態オフ）にする
 */
function reportVariants(report: Report, variants: Bucket): void {
  if (!variants.size) return;
  const lines: string[] = [];
  const locs: Location[] = [];
  for (const [ch, [count, chLocs]] of variants) {
    const [, code, visible] = describeChar(ch);
    lines.push(`「${visible || code}」${code} ×${count} → 候補「${VARIANT_HINTS.get(ch)}」`);
    for (const loc of chLocs) {
      loc.detail = visible || code;
      locs.push(loc);
    }
  }
  const f = report.add(new Finding(
    "CHARS_VARIANT", "error", `一般的な字に置き換えられる異体字が ${variants.size} 種類あります`,
    "髙・﨑・𠮷 などの異体字は JIS第1・第2水準にないため使用できません（「使用できない文字」と同じエラーになります）。" +
      "氏名・地名に多い字です。置き換えると表記が変わるので、相手方・本人の表記を変えてよいか確かめてください。\n" +
      lines.join("\n"),
    ["Word で Ctrl+H（置換）を開き、候補の字に置き換える",
      "「修正版を作成」の「異体字を一般的な字に置き換え（β）」でも置き換えられる（初期状態はオフ。置き換えた字は結果に表示されます）"],
    { sensitive: true },
  ));
  f.locations = locs;
  f.count = bucketCount(variants);
  f.auto_fixable = true;
}

/** JIS X 0213 には収録されているが JIS X 0208 にはない記号（①・㈱・㎡ など） */
function reportX0213Symbols(report: Report, symbols: Bucket): void {
  if (!symbols.size) return;
  const lines: string[] = [];
  const locs: Location[] = [];
  for (const [ch, [count, chLocs]] of symbols) {
    const [, code, visible] = describeChar(ch);
    const repl = REPLACEMENTS.get(ch);
    const hint = repl && strip(repl) ? ` → 置き換えるなら「${repl}」` : "";
    lines.push(`「${visible || code}」${code} ×${count}（${symbolEvidence(ch)}）${hint}`);
    for (const loc of chLocs) {
      loc.detail = visible || code;
      locs.push(loc);
    }
  }
  const f = report.add(new Finding(
    "CHARS_X0213", "warning", `環境によって表示が異なる記号が ${symbols.size} 種類あります`,
    "丸数字・単位記号・ローマ数字などは、公式資料の「JIS X 0213 の第1・第2水準」に含まれるかが明確ではありません。" +
      "実アップロード検証では ①・⑳・㉑・㎡・㎝・㈱・№・Ⅰ・㍻ など18文字が文書確認を通りました（印刷結果は未確認）。" +
      "「文書確認」画面で正しく表示されるか確認してください。\n" + lines.join("\n"),
    ["「文書確認」画面で正しく表示されることを確認する",
      "心配な場合は「修正版を作成」で一般的な表記に置き換える（例：① → (1)、㈱ →（株）、㎡ → 平方メートル）"],
    { sensitive: true },
  ));
  f.locations = locs;
  f.count = bucketCount(symbols);
  f.auto_fixable = Array.from(symbols.keys()).some(canReplace);
}

const SYMBOL_FONTS = ["Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Symbol"];

export function check_symbols(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const [part, r] of ctx.runs()) {
    const sym = r.find("w:sym", NS);
    const fonts = r.find("w:rPr/w:rFonts", NS);
    const fontNames = new Set<string | undefined>();
    if (fonts !== null) for (const a of ["ascii", "hAnsi", "eastAsia"]) fontNames.add(fonts.get(q(`w:${a}`)));
    const symFont = Array.from(fontNames).filter((n): n is string => n !== undefined && SYMBOL_FONTS.includes(n));
    if (sym !== null) {
      locs.push(ctx.location(part, r, undefined, `記号フォント ${sym.get(q("w:font")) ?? "None"}`));
    } else if (symFont.length && strip(runText(r))) {
      locs.push(ctx.location(part, r, shorten(runText(r), 20), `フォント ${symFont.join(", ")}`));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "SYMBOL_FONT", "error", "記号フォント（Wingdings など）の文字があります",
      "「挿入」→「記号と特殊文字」で入れた記号は、別の文字として扱われエラーになります。",
      ["該当する記号を削除し、通常の文字（※、○、□ など）で入力し直す"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
  }
}

export function check_special_hyphens(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const el of iterTag(part.root, "w:noBreakHyphen")) locs.push(ctx.location(part, el, undefined, "改行しないハイフン"));
    for (const el of iterTag(part.root, "w:softHyphen")) locs.push(ctx.location(part, el, undefined, "任意指定のハイフン"));
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "SPECIAL_HYPHEN", "warning", "特殊なハイフンが含まれています",
      "Ctrl+Shift+- などで入る特殊なハイフンです。",
      ["該当箇所のハイフンを通常の「-」または「－」で入力し直す"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
    f.auto_fixable = true;
  }
}
