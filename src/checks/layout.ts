// 用紙・余白・ページ・段落の配置の検査（Python 版 checks/layout.py）

import {
  DocxPackage, iterTag, nearestParagraph, NS, onOff, paragraphText, q, runText, twips, W_BR, W_P, W_R, W_T, W_VAL,
} from "../docx.ts";
import { Finding, Location, Report } from "../model.ts";
import { fmtFixed, fmtG, isDigitStr, pyInt, strip } from "../py.ts";
import { Element } from "../xml.ts";
import { CheckContext } from "./context.ts";
import {
  A4_TWIPS, type Edge, MAX_PAGES, MIN_FONT_PT, MIN_MARGINS, minimumFor, minMarginTwips, TEMPLATE_URL, TWIPS_PER_MM,
} from "./rules.ts";

const EDGE_NAMES: Record<Edge, string> = { top: "上", bottom: "下", left: "左", right: "右" };

function sections(pkg: DocxPackage): Element[] {
  const body = pkg.xml(pkg.mainName)!;
  return Array.from(iterTag(body, "w:sectPr"));
}

function isVertical(direction: Element | null): boolean {
  if (direction === null) return false;
  const v = direction.get(W_VAL);
  return !(v === "lrTb" || v === "lrTbV" || v === "tb" || v === "tbV");
}

export function check_pages(report: Report, ctx: CheckContext): void {
  const app = ctx.pkg.appProperties();
  const pages = app !== null ? app.find("ep:Pages", NS) : null;
  if (pages === null || !isDigitStr(strip(pages.text || ""))) {
    report.add(new Finding("PAGE_COUNT_UNKNOWN", "info", "ページ数を取得できませんでした",
      `Wordで開いて ${MAX_PAGES} ページ以内か確認してください。`));
    return;
  }
  const n = pyInt(pages.text);
  if (n > MAX_PAGES) {
    // 2026-11-28 の実例：7ページの文書は、アップロードは通ったが、次のイメージファイルの作成（プレビュー）で
    // 「ページ数オーバーです。5ページまでで作成してください。」のエラーになった
    report.add(new Finding(
      "PAGE_COUNT", "error", `ページ数が ${MAX_PAGES} ページを超えています（${n} ページ）`,
      `e内容証明で作れるのは ${MAX_PAGES} ページまでです。アップロードは通っても、次のイメージファイルの作成` +
        `（プレビュー）で「ページ数オーバーです。${MAX_PAGES}ページまでで作成してください。」のエラーになります` +
        "（実例）。ページ数は Word で最後に保存したときの記録です。",
      ["内容を減らすか、文書を分けて差し出す"],
    ));
  } else {
    report.add(new Finding("PAGE_COUNT_OK", "info", `ページ数：${n} ページ（Word保存時の記録・上限${MAX_PAGES}）`));
  }
}

export function check_layout(report: Report, ctx: CheckContext): void {
  const secs = sections(ctx.pkg);
  if (!secs.length) return;
  const orients: string[] = [];
  const notA4: string[] = [];
  const marginNg: string[] = [];
  const directionNg: string[] = [];
  const cols: string[] = [];
  const borders: string[] = [];
  const lineNumbers: string[] = [];
  secs.forEach((s, idx) => {
    const label = secs.length > 1 ? `セクション${idx + 1}` : "文書全体";
    const sz = s.find("w:pgSz", NS);
    const w = sz !== null ? twips(sz.get(q("w:w"))) : 0;
    const h = sz !== null ? twips(sz.get(q("w:h"))) : 0;
    const landscape = w > h;
    orients.push(landscape ? "横" : "縦");
    if (!(Math.abs(Math.min(w, h) - A4_TWIPS[0]) < 60 && Math.abs(Math.max(w, h) - A4_TWIPS[1]) < 60)) {
      notA4.push(`${label}: ${fmtFixed(w / TWIPS_PER_MM, 0)}×${fmtFixed(h / TWIPS_PER_MM, 0)}mm`);
    }

    const mar = s.find("w:pgMar", NS);
    if (mar !== null) {
      const t: Record<Edge, number> = {
        top: Math.abs(twips(mar.get(q("w:top")))),
        bottom: Math.abs(twips(mar.get(q("w:bottom")))),
        left: Math.abs(twips(mar.get(q("w:left")))),
        right: Math.abs(twips(mar.get(q("w:right")))),
      };
      const minimum = MIN_MARGINS[landscape ? "landscape" : "portrait"];
      const short = minimum.filter(([k, mm]) => t[k] < minMarginTwips(mm));
      if (short.length) {
        marginNg.push(`${label}: ` + short.map(([k, mm]) => `${EDGE_NAMES[k]} ${fmtFixed(t[k] / TWIPS_PER_MM, 2)}mm（${mm}mm以上）`).join("、"));
      }
    }

    const vertical = isVertical(s.find("w:textDirection", NS));
    if (landscape !== vertical) {
      directionNg.push(`${label}: A4${landscape ? "横" : "縦"}置きなのに${vertical ? "縦" : "横"}書き`);
    }

    const c = s.find("w:cols", NS);
    if (c !== null && pyInt(c.get(q("w:num"), "1")) > 1) cols.push(`${label}: ${c.get(q("w:num"))}段`);
    const pb = s.find("w:pgBorders", NS);
    if (pb !== null && pb.children.some((b) => { const v = b.get(W_VAL); return !(v === undefined || v === "none" || v === "nil"); })) {
      borders.push(label);
    }
    if (s.find("w:lnNumType", NS) !== null) lineNumbers.push(label);
  });

  const mixed = new Set(orients).size > 1;
  if (mixed) {
    report.add(new Finding(
      "ORIENTATION_MIXED", "error", "縦置きと横置きのページが混在しています",
      "検出：" + orients.join("、"),
      ["「レイアウト」→「印刷の向き」で全ページを同じ向きにそろえる"],
    ));
  }
  if (notA4.length) {
    const f = report.add(new Finding(
      "PAPER_SIZE", "error", "用紙サイズが A4 ではありません",
      "用紙は「A4縦置き・横書き」か「A4横置き・縦書き」のどちらかにする必要があります。",
      ["日本郵便の雛形ファイルを使い、本文を「テキストのみ保持」で貼り付ける", `雛形：${TEMPLATE_URL}`],
    ));
    f.locations = notA4.map((d) => new Location("用紙", d));
  }
  if (directionNg.length) {
    const f = report.add(new Finding(
      "TEXT_DIRECTION", "error", "用紙の向きと縦書き・横書きの組み合わせが違います",
      "使えるのは「A4縦置き・横書き」か「A4横置き・縦書き」の組み合わせだけです。",
      ["横書きなら A4縦置きの雛形、縦書きなら A4横置きの雛形を使って作り直す", `雛形：${TEMPLATE_URL}`],
    ));
    f.locations = directionNg.map((d) => new Location("書字方向", d));
  }
  if (marginNg.length) {
    const f = report.add(new Finding(
      "MARGIN_MIN", "error", "余白が規定より狭いところがあります",
      "横書きは上・左・右 15mm 以上・下 70mm 以上、縦書きは上・下・右 15mm 以上・左 70mm 以上が必要です。" +
        "e内容証明では「余白が以下の規定値より小さくならないように設定してください」というエラーになります。\n" +
        "0.01mm 足りないだけでもエラーになります。Word の画面で「15 mm」と表示されていても、" +
        "内部では 14.99mm のことがあります（下（縦書きは左）の 70mm は、e内容証明が証明文を入れる場所です）。",
      ["「修正版を作成」で余白を規定の最小値まで広げる（足りない分だけを広げます）",
        "Word で直す場合は「レイアウト」→「余白」→「ユーザー設定の余白」で、15mm の所を 15.1mm、70mm の所を 70.1mm のように少し大きくする",
        "または雛形ファイルを使い、雛形の余白を変更しない", `雛形：${TEMPLATE_URL}`],
    ));
    f.locations = marginNg.map((d) => new Location("余白", d));
    f.auto_fixable = true;
  }
  if (!(notA4.length || marginNg.length || directionNg.length || mixed)) {
    const layout = orients[0] === "横" ? "A4横置き・縦書き" : "A4縦置き・横書き";
    report.add(new Finding("TEMPLATE_LAYOUT_OK", "info", `用紙・余白：${layout}、余白は規定以上`));
  }
  if (borders.length) {
    const f = report.add(new Finding(
      "PAGE_BORDER", "warning", "ページ罫線が設定されています",
      "文字以外の装飾として扱われ、エラーになる可能性があります。",
      ["「デザイン」→「ページ罫線」→「罫線なし」にする"],
    ));
    f.locations = borders.map((d) => new Location("ページ罫線", d));
  }
  if (lineNumbers.length) {
    const f = report.add(new Finding(
      "LINE_NUMBERS", "warning", "行番号が表示される設定になっています",
      "余白に行番号が印字されます。",
      ["「レイアウト」→「行番号」→「なし」にする"],
    ));
    f.locations = lineNumbers.map((d) => new Location("行番号", d));
  }
  const body = ctx.pkg.xml(ctx.pkg.mainName)!;
  const bg = body.find("w:background", NS);
  if (bg !== null) {
    const color = bg.get(q("w:color"));
    if (!(color === undefined || color === "auto" || color === "FFFFFF" || color === "ffffff") || bg.length) {
      report.add(new Finding(
        "BACKGROUND", "warning", "ページの背景色が設定されています",
        "文字以外の装飾として扱われ、エラーになる可能性があります。",
        ["「デザイン」→「ページの色」→「色なし」にする"],
      ));
    }
  }
  if (cols.length) {
    const f = report.add(new Finding(
      "COLUMNS", "warning", "段組みが設定されています", "",
      ["「レイアウト」→「段組み」→「1段」にする"],
    ));
    f.locations = cols.map((d) => new Location("段組み", d));
  }
}

function stylePpr(ctx: CheckContext, p: Element, tag: string): Element | null {
  let el = p.find(`w:pPr/${tag}`, NS);
  if (el === null) el = ctx.styles.findInChain(ctx.styles.paraStyleId(p), `w:pPr/${tag}`);
  return el;
}

export function check_frames(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const [part, p] of ctx.paragraphs()) {
    const fp = stylePpr(ctx, p, "w:framePr");
    if (fp !== null && strip(paragraphText(p))) {
      const dc = fp.get(q("w:dropCap"));
      const kind = dc !== undefined && dc !== "none" ? "ドロップキャップ" : "位置を固定した段落（枠）";
      locs.push(ctx.location(part, p, undefined, kind));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "FRAME", "warning", `位置を固定した段落（枠）が ${locs.length} 個あります`,
      "テキストボックスと同じように扱われ、「文字の重なり」や「図形等」のエラーになる可能性があります。",
      ["段落を選択 →「レイアウト」→「位置」→「行内」にする、またはドロップキャップを「なし」にする"],
    ));
    f.locations = locs;
  }
}

/** 本文の段落ごとに、属するセクションの sectPr を返す */
function sectionForParagraphs(body: Element): Map<Element, Element | null> {
  const final = body.find("w:sectPr", NS);
  const mapping = new Map<Element, Element | null>();
  let pending: Element[] = [];
  for (const p of body.iter(W_P)) {
    pending.push(p);
    const sp = p.find("w:pPr/w:sectPr", NS);
    if (sp !== null) {
      for (const x of pending) mapping.set(x, sp);
      pending = [];
    }
  }
  for (const x of pending) mapping.set(x, final);
  return mapping;
}

export function check_indent(report: Report, ctx: CheckContext): void {
  const bodyPart = ctx.parts[0];
  const body = bodyPart.root.find("w:body", NS);
  if (body === null) return;
  const secs = sectionForParagraphs(body);
  const locs: Location[] = [];
  for (const p of iterTag(bodyPart.root, "w:p")) {
    const sect = secs.get(p);
    if (sect === undefined || sect === null || !strip(paragraphText(p))) continue;
    let skip = false;
    for (const a of p.iterancestors()) if (a.localName === "tbl" || a.localName === "txbxContent") skip = true;
    if (skip) continue; // 表・テキストボックスは別の項目でエラーになる
    const ind = stylePpr(ctx, p, "w:ind");
    if (ind === null) continue;

    const val = (...names: string[]): number => {
      for (const n of names) {
        const v = ind.get(q(`w:${n}`));
        if (v !== undefined) return twips(v);
      }
      return 0.0;
    };
    const has = (name: string) => !!ind.get(q(`w:${name}`));

    const char = MIN_FONT_PT * 20; // 字数指定（1/100字）を twip に直すときの 1 字の幅（目安）
    const start = has("startChars") || has("leftChars") ? (val("startChars", "leftChars") / 100) * char : val("start", "left");
    const end = has("endChars") || has("rightChars") ? (val("endChars", "rightChars") / 100) * char : val("end", "right");
    const hanging = has("hangingChars") ? (val("hangingChars") / 100) * char : val("hanging");
    const firstStart = start - hanging; // 1行目の書き始め
    if (Math.min(firstStart, start, end) >= 0) continue;
    const sz = sect.find("w:pgSz", NS);
    const mar = sect.find("w:pgMar", NS);
    if (sz === null || mar === null) continue;
    const landscape = twips(sz.get(q("w:w"))) > twips(sz.get(q("w:h")));
    const vertical = isVertical(sect.find("w:textDirection", NS));
    const kind = landscape ? "landscape" : "portrait";
    // 横書きは左右、縦書きは上下（行の始まりが上）が字下げの方向
    const [startEdge, endEdge]: [Edge, Edge] = vertical ? ["top", "bottom"] : ["left", "right"];
    const problems: string[] = [];
    for (const [edge, amount] of [[startEdge, Math.min(firstStart, start)], [endEdge, end]] as [Edge, number][]) {
      const distance = Math.abs(twips(mar.get(q(`w:${edge}`)))) + amount;
      const min = minimumFor(kind, edge);
      if (distance < minMarginTwips(min)) {
        problems.push(`${EDGE_NAMES[edge]}端から ${fmtFixed(distance / TWIPS_PER_MM, 1)}mm（${min}mm 以上が必要）`);
      }
    }
    if (problems.length) locs.push(ctx.location(bodyPart, p, undefined, problems.join("、")));
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "INDENT_OUTSIDE", "warning", `余白の内側まではみ出す段落が ${locs.length} 個あります`,
      "マイナスのインデント（字下げ）で、文字が規定の余白の内側に入っています。" +
        "実際の余白が規定より狭くなるため、エラーになる可能性があります。",
      ["段落を選択 →「レイアウト」→「インデント」の左右を 0 以上にする"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
  }
}

export function check_line_spacing(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const [part, p] of ctx.paragraphs()) {
    if (!strip(paragraphText(p))) continue;
    const sp = stylePpr(ctx, p, "w:spacing");
    if (sp === null || sp.get(q("w:lineRule")) !== "exact" || sp.get(q("w:line")) === undefined) continue;
    const linePt = twips(sp.get(q("w:line"))) / 20;
    const sizes: number[] = [];
    for (const r of p.iter(W_R)) if (strip(runText(r))) sizes.push(ctx.styles.fontSizePt(r));
    if (sizes.length && linePt < Math.max(...sizes)) {
      locs.push(ctx.location(part, p, undefined, `行間 固定値 ${fmtG(linePt)}pt ＜ 文字 ${fmtG(Math.max(...sizes))}pt`));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "LINE_SPACING_EXACT", "warning", `行間が文字より狭い段落が ${locs.length} 個あります`,
      "行間を「固定値」で文字の大きさより狭くしていると、文字が切れたり「文字の重なり」のエラーになる可能性があります。",
      ["段落を選択 →「ホーム」→「段落」→「行間」を「1行」にする"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
  }
}

/** 明示的な改ページ・セクション区切りから、白紙ページになりそうな箇所を推定する */
export function check_blank_pages(report: Report, ctx: CheckContext): void {
  const body = ctx.parts[0].root.find("w:body", NS);
  if (body === null) return;
  const pages: boolean[] = [false]; // ページごとに「文字や表があるか」
  const oddEven: string[] = [];
  const W_DRAWING = q("w:drawing");
  const W_PICT = q("w:pict");

  for (const el of body.children) {
    const tag = el.localName;
    if (tag === "tbl") {
      pages[pages.length - 1] = true;
      continue;
    }
    const paragraphs = tag === "p" ? [el] : tag === "sdt" ? Array.from(el.iter(W_P)) : [];
    for (const p of paragraphs) {
      const pbb = p.find("w:pPr/w:pageBreakBefore", NS);
      if (pbb !== null && onOff(pbb)) pages.push(false);
      for (const node of p.iter(W_T, W_BR, W_DRAWING, W_PICT)) {
        if (nearestParagraph(node) !== p) continue;
        if (node.tag === W_BR) {
          if (node.get(q("w:type")) === "page") pages.push(false);
        } else if (node.tag === W_T) {
          if (strip(node.text || "")) pages[pages.length - 1] = true;
        } else {
          pages[pages.length - 1] = true;
        }
      }
      const sp = p.find("w:pPr/w:sectPr", NS);
      if (sp !== null) {
        const kindEl = sp.find("w:type", NS);
        const kind = kindEl !== null ? kindEl.get(W_VAL) : "nextPage";
        if (kind === "oddPage" || kind === "evenPage") oddEven.push(kind);
        if (kind !== "continuous") pages.push(false);
      }
    }
  }
  // 1ページしかない場合（空の雛形など）は白紙ページとは扱わない
  const blank = pages.length > 1 ? pages.flatMap((has, i) => (has ? [] : [i + 1])) : [];
  if (blank.length || oddEven.length) {
    const f = report.add(new Finding(
      "BLANK_PAGE", "warning", "白紙のページができている可能性があります",
      "白紙のページがあると「白紙のページがあります」というエラーになります（日本郵便のよくある質問）。" +
        "改ページの位置から推定しているため、実際のページは Word の表示で確認してください。",
      ["「ホーム」→「編集記号の表示/非表示」（¶）で改ページ・セクション区切りを表示し、不要なものを削除する",
        "文書の最後の空の段落や改ページを削除する"],
    ));
    f.locations = blank.map((i) => new Location("ページ", "", `改ページで区切った ${i} 番目のページに文字がない`));
    f.locations.push(...oddEven.map(() => new Location("セクション区切り", "", "奇数/偶数ページから開始（白紙ページが自動で入ることがある）")));
  }
}
