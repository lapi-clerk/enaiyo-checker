// 文字の装飾・均等割り付け・文字間隔などの書式の検査（Python 版 checks/formatting.py）

import { fitTextGroups, iterTag, NS, onOff, paragraphText, q, runText, shorten, twips, W_T, W_VAL } from "../docx.ts";
import { Finding, Location, Report } from "../model.ts";
import { fmtFixed, fmtPlusG, strip } from "../py.ts";
import { Element } from "../xml.ts";
import { CheckContext } from "./context.ts";

export type Rule = [tag: string, label: string, isOn: (el: Element) => boolean];

const notIn = (v: string | undefined, values: (string | undefined)[]) => !values.includes(v);
const always = () => true;

// 作成規定「太字・斜体のみのサポート（その他装飾はエラーとなります。）」
// Word のフォント画面で「文字飾り」等に並ぶもの・囲み線・網かけ・文字の効果をエラーとする
export const DECORATIONS: Rule[] = [
  ["w:u", "下線", (el) => notIn(el.get(W_VAL), ["none"])],
  ["w:strike", "取り消し線", (el) => onOff(el)],
  ["w:dstrike", "二重取り消し線", (el) => onOff(el)],
  ["w:shadow", "影", (el) => onOff(el)],
  ["w:outline", "中抜き", (el) => onOff(el)],
  ["w:emboss", "浮き出し", (el) => onOff(el)],
  ["w:imprint", "浮き彫り", (el) => onOff(el)],
  ["w:caps", "すべて大文字", (el) => onOff(el)],
  ["w:smallCaps", "小型英大文字", (el) => onOff(el)],
  ["w:em", "傍点", (el) => notIn(el.get(W_VAL), [undefined, "none"])],
  ["w:bdr", "囲み線", (el) => notIn(el.get(W_VAL), [undefined, "none", "nil"])],
  ["w:shd", "網かけ", (el) => notIn(el.get(W_VAL), [undefined, "clear", "nil"])
    || notIn(el.get(q("w:fill")), [undefined, "auto", "FFFFFF", "ffffff"])],
  ["w:effect", "文字の効果（アニメーション）", (el) => notIn(el.get(W_VAL), [undefined, "none"])],
  ["w14:glow", "文字の効果（光彩）", always],
  ["w14:shadow", "文字の効果（影）", always],
  ["w14:reflection", "文字の効果（反射）", always],
  ["w14:textOutline", "文字の効果（文字の輪郭）", always],
  ["w14:props3d", "文字の効果（3-D）", always],
  // 実アップロード検証：蛍光ペンは「文字の装飾…」のエラーで NG
  ["w:highlight", "蛍光ペン", (el) => notIn(el.get(W_VAL), [undefined, "none"])],
];

// 装飾に当たるかがはっきりしないもの（警告）
export const SOFT_DECORATIONS: Rule[] = [
  ["w:color", "文字の色", (el) => notIn(el.get(W_VAL), [undefined, "auto", "000000"])
    && notIn(el.get(q("w:themeColor")), ["text1", "dark1"])],
  // 実アップロード検証：上付きは文書確認を通った（印刷結果は未確認。下付きは未確認）
  ["w:vertAlign", "上付き/下付き", (el) => ["superscript", "subscript"].includes(el.get(W_VAL) as string)],
];

function findDecorations(ctx: CheckContext, r: Element, table: Rule[]): string[] {
  const found: string[] = [];
  for (const [tag, label, isOn] of table) {
    const el = ctx.styles.effectiveRpr(r, tag);
    if (el !== null && isOn(el)) found.push(label);
  }
  return found;
}

type Bucket = Map<string, [number, Location[]]>;

/**
 * run に直接付いた「下線なし」と「色：自動」の組。両方あれば [u, color] を返す。
 * ハイパーリンクの青字・下線を手で消したときの名残で、ハイパーリンクを解除してもこれが残っていた文書は
 * e内容証明のアップロードでエラーになり、この 2 つを消すと通った（2026-12-03 の実例。どちらが原因かは未確認）
 */
export function linkFormatLeft(r: Element): [Element, Element] | null {
  const rpr = r.find("w:rPr", NS);
  if (rpr === null) return null;
  const u = rpr.find("w:u", NS);
  const color = rpr.find("w:color", NS);
  if (u !== null && u.get(W_VAL) === "none" && color !== null && color.get(W_VAL) === "auto") return [u, color];
  return null;
}

/** ハイパーリンクの外にある「下線なし」「色：自動」の組（リンク内はハイパーリンクの項目と自動修正で扱う） */
export function check_link_format_left(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  let n = 0;
  for (const [part, r] of ctx.runs()) {
    const text = runText(r);
    if (!strip(text) || linkFormatLeft(r) === null) continue;
    let inLink = false;
    for (const _ of r.iterancestors(q("w:hyperlink"))) inLink = true;
    if (inLink) continue;
    n += 1;
    if (locs.length < 3) locs.push(ctx.location(part, r, shorten(text, 30), "下線なし・色：自動"));
  }
  if (!n) return;
  const f = report.add(new Finding(
    "LINK_FORMAT_LEFT", "warning", `「下線なし」「色：自動」が直接付いた文字があります（${n}箇所）`,
    "ハイパーリンクの青字・下線を手で消したときに残る書式です。見た目は変わりませんが、実例：ハイパーリンクを" +
      "解除した後もこの指定が残っていた文書は e内容証明のアップロードでエラーになり、この指定を消すと通りました" +
      "（下線と色のどちらが原因かは未確認）。",
    ["「修正版を作成」で指定を外す（見た目は変わりません）",
      "Word で直す場合は、該当の文字を選んで Ctrl+スペースで文字の書式を解除し、必要なら文字サイズ・太字を付け直す"],
  ));
  f.locations = locs;
  f.count = n;
  f.auto_fixable = true;
}

export function check_decorations(report: Report, ctx: CheckContext): void {
  const hard: Bucket = new Map();
  const soft: Bucket = new Map();
  for (const [part, r] of ctx.runs()) {
    const text = runText(r);
    if (!strip(text)) continue;
    for (const [bucket, table] of [[hard, DECORATIONS], [soft, SOFT_DECORATIONS]] as [Bucket, Rule[]][]) {
      for (const label of findDecorations(ctx, r, table)) {
        let entry = bucket.get(label);
        if (!entry) bucket.set(label, (entry = [0, []]));
        entry[0] += 1;
        if (entry[1].length < 3) entry[1].push(ctx.location(part, r, shorten(text, 30), label));
      }
    }
  }
  const locsOf = (b: Bucket) => Array.from(b.values()).flatMap(([, l]) => l);
  const countOf = (b: Bucket) => Array.from(b.values()).reduce((n, [c]) => n + c, 0);
  if (hard.size) {
    const f = report.add(new Finding(
      "DECORATION", "error", `太字・斜体以外の文字の装飾があります（${Array.from(hard.keys()).join("、")}）`,
      "e内容証明で使える文字の装飾は太字と斜体だけです（日本郵便の作成規定「その他装飾はエラーとなります」）。" +
        "ハイパーリンクの下線もこれに当たります。実例：下線・蛍光ペンは「図形・表が含まれているか、文字の装飾、" +
        "ヘッダー等の設定がされています。」というエラーになりました。",
      ["該当の文字を選択 → Ctrl+D → 下線・文字飾りをすべて外す（太字・斜体はそのままでよい）",
        "囲み線・網かけは「ホーム」の「囲み線」「文字の網かけ」ボタンで外す"],
    ));
    f.locations = locsOf(hard);
    f.count = countOf(hard);
    f.auto_fixable = true;
  }
  if (soft.size) {
    const f = report.add(new Finding(
      "DECORATION_SOFT", "warning", `文字の色・上付き/下付きが使われています（${Array.from(soft.keys()).join("、")}）`,
      "作成規定の「装飾」に当たるかがはっきりしない書式です。上付きは実アップロード検証で文書確認を通りましたが、" +
        "印刷結果は未確認です。「文書確認」画面の表示を確認してください。",
      ["該当の文字を選択 →「ホーム」→「フォントの色」を「自動」にする",
        "上付き・下付きは Ctrl+D →「上付き」「下付き」のチェックを外す"],
    ));
    f.locations = locsOf(soft);
    f.count = countOf(soft);
    f.auto_fixable = true;
  }
}

export function check_distribute(report: Report, ctx: CheckContext): void {
  const fitLocs: Location[] = [];
  const paraLocs: Location[] = [];
  for (const [part, p] of ctx.paragraphs()) {
    // Word は均等割り付けした文字を1字ずつ別の run に分けることがあるため、まとまりごとに数える
    for (const group of fitTextGroups(p)) {
      const fit = group[0].find("w:rPr/w:fitText", NS)!;
      const size = ctx.styles.fontSizePt(group[0]);
      const v = fit.get(W_VAL);
      const width = v ? twips(v) / (size * 20) : 0;
      const text = group.map(runText).join("");
      const detail = width ? `${fmtFixed(width, 1)}字分に均等割り付け` : "文字の均等割り付け";
      fitLocs.push(ctx.location(part, group[0], shorten(text, 30), detail));
    }
  }
  for (const [part, r] of ctx.runs()) {
    // スタイルから引き継いだ均等割り付け（まれ）
    if (r.find("w:rPr/w:fitText", NS) === null && ctx.styles.effectiveRpr(r, "w:fitText") !== null) {
      fitLocs.push(ctx.location(part, r, shorten(runText(r), 30), "スタイルによる文字の均等割り付け"));
    }
  }
  for (const [part, p] of ctx.paragraphs()) {
    const align = ctx.styles.paraAlignment(p);
    if (align === "distribute" || align === "thaiDistribute") {
      const text = paragraphText(p);
      if (strip(text)) paraLocs.push(ctx.location(part, p, shorten(text, 30), "段落の均等割り付け"));
    }
  }
  // 同じ文字列の重複をまとめる（fitText は1文字ごとに run が分かれることがある）
  const seen = new Set<string>();
  const merged: Location[] = [];
  for (const loc of fitLocs) {
    const key = JSON.stringify([loc.area, loc.snippet, loc.detail]);
    if (!seen.has(key)) {
      seen.add(key);
      merged.push(loc);
    }
  }
  if (merged.length) {
    // 実アップロード検証：文字の均等割り付けは NG（「文字の装飾…」「文字の重なりを検出しました」）
    const f = report.add(new Finding(
      "DISTRIBUTE", "error", `文字の均等割り付けが ${merged.length} 箇所あります`,
      "文字数を指定した均等割り付けは見た目では分かりにくく、「文書確認」でエラーになる代表的な原因です" +
        "（実例：「文字の重なりを検出しました」などのエラー）。",
      ["「修正版を作成」で直し方を選ぶ：全角スペースで幅をそろえる（おすすめ）／均等割り付けを外すだけ／自動では直さない",
        "Word で直す場合：該当の文字列を選択 →「ホーム」→「均等割り付け」ボタン →「解除」し、文字の間隔は全角スペースでそろえる",
        "どの方法でも、直した後に項目名の位置や幅がそろっているかを必ず確認する"],
    ));
    f.locations = merged;
    f.count = merged.length;
    f.auto_fixable = true;
  }
  if (paraLocs.length) {
    // 実アップロード検証：段落の配置を「均等割り付け」にしただけの文書は文書確認を通った
    const f = report.add(new Finding(
      "DISTRIBUTE_PARAGRAPH", "warning", `段落の配置が「均等割り付け」の段落が ${paraLocs.length} 個あります`,
      "段落全体を均等割り付けにしただけの文書は、実アップロード検証で文書確認を通りました（印刷結果は未確認）。" +
        "文字の間隔が大きく広がっていないか、「文書確認」画面で確認してください。",
      ["段落を選択 →「ホーム」→「両端揃え」または「左揃え」に変更する"],
    ));
    f.locations = paraLocs;
    f.count = paraLocs.length;
    f.auto_fixable = true;
  }
}

export function check_char_spacing(report: Report, ctx: CheckContext): void {
  const spacingLocs: Location[] = [];
  const scaleLocs: Location[] = [];
  for (const [part, r] of ctx.runs()) {
    if (!strip(runText(r)) || ctx.styles.effectiveRpr(r, "w:fitText") !== null) continue;
    // 文字の均等割り付けに付随する文字間隔は、均等割り付けの項目で扱う
    const w = ctx.styles.effectiveRpr(r, "w:w");
    if (w !== null && notIn(w.get(W_VAL), [undefined, "100"])) {
      scaleLocs.push(ctx.location(part, r, shorten(runText(r), 30), `文字の拡大/縮小 ${w.get(W_VAL)}%`));
    }
    const sp = ctx.styles.effectiveRpr(r, "w:spacing");
    if (sp !== null && notIn(sp.get(W_VAL), [undefined, "0"])) {
      const value = twips(sp.get(W_VAL)) / 20;
      spacingLocs.push(ctx.location(
        part, r, shorten(runText(r), 30), `文字間隔を${value > 0 ? "広げる" : "狭める"} ${fmtPlusG(value)}pt`));
    }
  }
  if (spacingLocs.length) {
    // 実アップロード検証：文字間隔を 2pt 広げた文書が「文字の重なりを検出しました」で NG
    const f = report.add(new Finding(
      "CHAR_SPACING", "error", `文字間隔の調整が ${spacingLocs.length} 箇所あります`,
      "文字間隔を広げたり狭めたりすると「文字の重なりを検出しました。行間のサイズや位置、文字間隔の設定を" +
        "見直してください。」というエラーになります（実例：2pt 広げた文書がエラー）。",
      ["該当の文字列を選択 → Ctrl+D →「詳細設定」→「文字間隔」を「標準」にする",
        "間隔を空けたい場合は全角スペースを入れる"],
    ));
    f.locations = spacingLocs.slice(0, 30);
    f.count = spacingLocs.length;
    f.auto_fixable = true;
  }
  if (scaleLocs.length) {
    const f = report.add(new Finding(
      "CHAR_SCALE", "warning", `文字の拡大/縮小（倍率）の調整が ${scaleLocs.length} 箇所あります`,
      "文字間隔の調整と同様に「文字の重なり」のエラーになる可能性があります（実例での確認はまだありません）。",
      ["該当の文字列を選択 → Ctrl+D →「詳細設定」→「倍率」を 100% にする"],
    ));
    f.locations = scaleLocs.slice(0, 30);
    f.count = scaleLocs.length;
    f.auto_fixable = true;
  }
}

export function check_east_asian_layout(report: Report, ctx: CheckContext): void {
  const rubyLocs: Location[] = [];
  const layoutLocs: Location[] = [];
  for (const part of ctx.parts) {
    for (const rb of iterTag(part.root, "w:ruby")) {
      const baseEl = rb.find("w:rubyBase", NS);
      const base = baseEl !== null ? Array.from(baseEl.iter(W_T), (t) => t.text ?? "").join("") : "";
      rubyLocs.push(ctx.location(part, rb, shorten(base || "（ルビ）", 20), "ルビ（ふりがな）"));
    }
    for (const r of iterTag(part.root, "w:r")) {
      const el = r.find("w:rPr/w:eastAsianLayout", NS);
      if (el !== null && strip(runText(r))) {
        const kind = el.get(q("w:vert")) ? "縦中横" : el.get(q("w:combine")) ? "組み文字" : "特殊配置";
        layoutLocs.push(ctx.location(part, r, shorten(runText(r), 20), kind));
      }
    }
  }
  const locs = [...rubyLocs, ...layoutLocs];
  if (locs.length) {
    const f = report.add(new Finding(
      "EAST_ASIAN_LAYOUT", "warning", "ルビ・縦中横・組み文字があります",
      "特殊な文字配置は「文書確認」で正しく表示されないことがあります。",
      ["ルビ：文字を選択 →「ホーム」→「ルビ」→「ルビの解除」",
        "縦中横・組み文字：「ホーム」→「拡張書式」→ 該当機能 →「解除」"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

export function check_hidden_text(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const [part, r] of ctx.runs()) {
    if (onOff(ctx.styles.effectiveRpr(r, "w:vanish")) && strip(runText(r))) {
      locs.push(ctx.location(part, r, shorten(runText(r), 30), "隠し文字"));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "HIDDEN_TEXT", "error", `隠し文字が ${locs.length} 箇所あります`,
      "画面には見えない文字が残っています。",
      ["「ホーム」→「編集記号の表示/非表示」（¶）で表示し、不要な隠し文字を削除する",
        "残したい場合は、選択して Ctrl+D →「隠し文字」のチェックを外す"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
    f.auto_fixable = true;
  }
}
