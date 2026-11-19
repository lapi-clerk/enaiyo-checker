// 文書の構造（リンク・フィールド・変更履歴・図表など）の検査（Python 版 checks/structure.py）

import { collectFields, DocxPackage, iterTag, NS, onOff, paragraphText, q, shorten, W_P, W_T } from "../docx.ts";
import { Finding, Location, Report } from "../model.ts";
import { sortedStr, strip } from "../py.ts";
import { Element } from "../xml.ts";
import { CheckContext } from "./context.ts";
import { MERGE_FIELD_KINDS, SCOPE_NOTE } from "./rules.ts";

const textOf = (el: Element, tag = W_T) => Array.from(el.iter(tag), (t) => t.text ?? "").join("");

function linkTarget(pkg: DocxPackage, partName: string, hl: Element): string {
  const rid = hl.get(q("r:id"));
  if (rid) {
    for (const [i, , target] of pkg.rels(partName)) if (i === rid) return target;
  }
  const anchor = hl.get(q("w:anchor"));
  return anchor ? `文書内リンク（${anchor}）` : "";
}

export function check_hyperlinks(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const hl of iterTag(part.root, "w:hyperlink")) {
      locs.push(ctx.location(part, hl, shorten(textOf(hl), 30), linkTarget(ctx.pkg, part.name, hl)));
    }
    for (const fld of collectFields(part.root)) {
      if (fld.kind === "HYPERLINK") {
        const words = fld.instr.split('"');
        const target = words.length > 1 ? words[1] : strip(fld.instr);
        locs.push(ctx.location(part, fld.anchor, shorten(fld.resultText, 30), target));
      }
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "HYPERLINK", "error", `ハイパーリンクが ${locs.length} 個あります`,
      "URL やメールアドレスを入力すると Word が自動でリンクにします。リンクが残っていると送信エラーになります。",
      ["リンク部分を右クリック →「ハイパーリンクの削除」（文字は残ります）",
        "まとめて解除：Ctrl+A で全選択 → Ctrl+Shift+F9",
        "再発防止：「ファイル」→「オプション」→「文章校正」→「オートコレクトのオプション」→" +
          "「入力オートフォーマット」で「インターネットとネットワークのアドレスをハイパーリンクに変更する」をオフ"],
    ));
    f.locations = locs;
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

const FIELD_NAMES: Record<string, string> = {
  PAGE: "ページ番号", NUMPAGES: "総ページ数", DATE: "日付", TIME: "時刻",
  CREATEDATE: "作成日", SAVEDATE: "保存日", PRINTDATE: "印刷日", TOC: "目次",
  REF: "相互参照", PAGEREF: "ページ参照", SEQ: "連番", AUTHOR: "作成者",
  FILENAME: "ファイル名", MERGEFIELD: "差し込みフィールド", EQ: "数式（囲い文字など）",
  FORMTEXT: "フォーム", FORMCHECKBOX: "フォーム", SYMBOL: "記号",
};

export function check_fields(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const fld of collectFields(part.root)) {
      const kind = fld.kind;
      if (kind === "HYPERLINK" || MERGE_FIELD_KINDS.has(kind) || !kind) continue;
      const name = Object.hasOwn(FIELD_NAMES, kind) ? FIELD_NAMES[kind] : kind;
      locs.push(ctx.location(part, fld.anchor, shorten(fld.resultText, 30) || undefined, `${name}：${kind}`));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "FIELD", "warning", `フィールド（自動で変わる文字）が ${locs.length} 個あります`,
      "日付・ページ番号・相互参照などの自動フィールドは、エラーや表示崩れの原因になります。",
      ["Ctrl+A で全選択 → Ctrl+Shift+F9 でフィールドを通常の文字に変換する"],
    ));
    f.locations = locs;
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

export function check_merge_fields(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const fld of collectFields(part.root)) {
      if (MERGE_FIELD_KINDS.has(fld.kind)) {
        locs.push(ctx.location(part, fld.anchor, shorten(fld.resultText, 30) || undefined, `差込フィールド：${fld.kind}`));
      }
    }
  }
  const settings = ctx.pkg.settings();
  const mailMerge = settings !== null && settings.find("w:mailMerge", NS) !== null;
  if (mailMerge) locs.push(new Location("文書の設定", "", "差し込み印刷の設定"));
  if (locs.length) {
    // 実アップロード検証：差し込み印刷の設定がなく、差込フィールドだけがある文書は文書確認を通った。
    // 公式Q&Aのエラーは差し込み印刷の設定がある場合と考え、その場合だけエラーにする
    const evidence = mailMerge ? "" :
      "差し込み印刷の設定がなく差込フィールドだけの文書は、実アップロード検証で文書確認を通りました" +
      "（フィールドの表示がそのまま印刷されるかは未確認）。";
    const f = report.add(new Finding(
      "MERGE_FIELD", mailMerge ? "error" : "warning", "差込フィールド（差し込み印刷）が設定されています",
      "「かんたん差出し」「差出し」では「差込フィールドが設定されています」というエラーになります" +
        "（日本郵便のよくある質問）。" + evidence + SCOPE_NOTE + "「差込差出し」で使う場合は、この項目は当てはまりません。",
      ["「差し込み文書」→「差し込み印刷の開始」→「標準の Word 文書」にする",
        "差込フィールドは、Ctrl+A → Ctrl+Shift+F9 で通常の文字に変換する（表示中の文字がそのまま残ります）"],
    ));
    f.locations = locs;
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

const REVISION_TAGS: [string, string][] = [
  ["ins", "挿入"], ["del", "削除"], ["moveFrom", "移動元"], ["moveTo", "移動先"],
  ["rPrChange", "書式変更"], ["pPrChange", "段落書式変更"], ["sectPrChange", "セクション変更"],
  ["tblPrChange", "表の変更"], ["trPrChange", "表の変更"], ["tcPrChange", "表の変更"],
  ["tblGridChange", "表の変更"], ["numberingChange", "番号の変更"],
  ["cellIns", "表の変更"], ["cellDel", "表の変更"], ["cellMerge", "表の変更"],
];

export function check_revisions(report: Report, ctx: CheckContext): void {
  const counts = new Map<string, number>();
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const [tag, label] of REVISION_TAGS) {
      for (const el of iterTag(part.root, `w:${tag}`)) {
        counts.set(label, (counts.get(label) ?? 0) + 1);
        if (locs.length < 20) {
          const text = tag === "del" ? textOf(el, q("w:delText")) : textOf(el);
          locs.push(ctx.location(part, el, shorten(text, 30) || undefined, label));
        }
      }
    }
  }
  const settings = ctx.pkg.settings();
  const tracking = settings !== null && onOff(settings.find("w:trackRevisions", NS));
  const total = Array.from(counts.values()).reduce((a, b) => a + b, 0);
  if (counts.size) {
    const f = report.add(new Finding(
      "REVISIONS", "error", `未反映の変更履歴が ${total} 件あります`,
      "内訳：" + Array.from(counts, ([k, v]) => `${k} ${v}件`).join("、"),
      ["「校閲」→「承諾」→「すべての変更を反映」",
        "「校閲」→「変更履歴の記録」をオフにして保存"],
    ));
    f.locations = locs;
    f.count = total;
    f.auto_fixable = true;
  }
  if (tracking) {
    report.add(new Finding(
      "TRACK_CHANGES_ON", "warning", "変更履歴の記録がオンになっています",
      "このまま編集すると変更履歴が残ります。",
      ["「校閲」→「変更履歴の記録」をオフにして保存"],
      { auto_fixable: true },
    ));
  }
}

export function check_comments(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const el of iterTag(part.root, "w:commentReference")) locs.push(ctx.location(part, el, undefined, "コメント"));
  }
  const hasPart = ctx.pkg.relatedParts("comments").length > 0;
  if (locs.length || hasPart) {
    const f = report.add(new Finding(
      "COMMENTS", "error", `コメント（吹き出し）が${locs.length ? ` ${locs.length} 件` : ""}あります`,
      "", ["「校閲」→「削除」→「ドキュメント内のすべてのコメントを削除」"],
    ));
    f.locations = locs;
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

export function check_content_controls(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const sdt of iterTag(part.root, "w:sdt")) {
      locs.push(ctx.location(part, sdt, shorten(textOf(sdt), 30) || undefined, "コンテンツコントロール"));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "CONTENT_CONTROL", "warning", `入力枠（コンテンツコントロール）が ${locs.length} 個あります`,
      "テンプレートの入力欄などに使われる枠です。",
      ["枠を右クリック →「コンテンツ コントロールの削除」（文字は残ります）"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
    f.auto_fixable = true;
  }
}

export function check_objects(report: Report, ctx: CheckContext): void {
  const textboxLocs: Location[] = [];
  const imageLocs: Location[] = [];
  for (const part of ctx.parts) {
    for (const el of [...iterTag(part.root, "w:drawing"), ...iterTag(part.root, "w:pict")]) {
      const all = Array.from(el.iter());
      const isTextbox = all.some((x) => x.localName === "txbxContent" || x.localName === "textbox");
      if (isTextbox) {
        textboxLocs.push(ctx.location(part, el, undefined, "テキストボックス：" + shorten(textOf(el), 20)));
      } else {
        const kind = all.some((x) => x.localName === "blip" || x.localName === "imagedata") ? "画像" : "図形・グラフ等";
        imageLocs.push(ctx.location(part, el, undefined, kind));
      }
    }
    for (const el of iterTag(part.root, "w:object")) imageLocs.push(ctx.location(part, el, undefined, "埋め込みオブジェクト"));
  }
  if (textboxLocs.length) {
    const f = report.add(new Finding(
      "TEXTBOX", "error", `テキストボックスが ${textboxLocs.length} 個あります`,
      "テキストボックスは使用できません。",
      ["テキストボックス内の文字をコピーして本文に貼り付け、テキストボックスを削除する"],
    ));
    f.locations = textboxLocs;
    f.count = textboxLocs.length;
  }
  if (imageLocs.length) {
    const f = report.add(new Finding(
      "IMAGE", "error", `画像・図形が ${imageLocs.length} 個あります`,
      "画像・図形・印影画像・グラフなどは使用できません。",
      ["該当の画像・図形をクリックして Delete キーで削除する"],
    ));
    f.locations = imageLocs;
    f.count = imageLocs.length;
  }
}

export function check_math(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const el of iterTag(part.root, "m:oMath")) {
      let nested = false;
      for (const a of el.iterancestors()) if (a.localName === "oMath") nested = true;
      if (nested) continue;
      locs.push(ctx.location(part, el, undefined, "数式：" + shorten(textOf(el, q("m:t")), 20)));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "MATH", "warning", `数式が ${locs.length} 個あります`,
      "数式は通常の文字として扱われず、「文字以外の図形等の情報があります」というエラーになる可能性があります" +
        "（実際にエラーになるかは未確認）。",
      ["数式を削除し、通常の文字で入力し直す（例：x＋1＝2）"],
    ));
    f.locations = locs;
    f.count = locs.length;
  }
}

export function check_tables(report: Report, ctx: CheckContext): void {
  const tables: [string, Element][] = [];
  const TBL = q("w:tbl");
  for (const part of ctx.parts) {
    for (const t of iterTag(part.root, "w:tbl")) {
      let nested = false;
      for (const a of t.iterancestors()) if (a.tag === TBL) nested = true;
      if (!nested) tables.push([part.area, t]);
    }
  }
  if (tables.length) {
    const f = report.add(new Finding(
      "TABLE", "error", `表が ${tables.length} 個あります`,
      "e内容証明では表は使用できません（日本郵便の作成規定）。罫線のない表をレイアウト用に使っている場合も対象です。",
      ["表を選択 →「レイアウト」（表ツール）→「表の解除」→「タブ」または「段落記号」で文字に変換する",
        "変換後、文字の位置を全角スペースや改行で整える"],
    ));
    for (const [area, t] of tables) {
      let first = "";
      for (const p of t.iter(W_P)) {
        const s = paragraphText(p);
        if (strip(s)) {
          first = s;
          break;
        }
      }
      f.locations.push(new Location(area === "本文" ? "表" : `${area}・表`, shorten(first, 30)));
    }
    f.count = tables.length;
  }
}

export function check_headers_footers(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    if (part.area !== "ヘッダー" && part.area !== "フッター") continue;
    const text = strip(Array.from(iterTag(part.root, "w:p"), paragraphText).join(""));
    const hasField = collectFields(part.root).length > 0;
    if (text || hasField) {
      locs.push(new Location(part.area, shorten(text, 30), hasField && !text ? "ページ番号などのフィールド" : ""));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "HEADER_FOOTER", "warning", "ヘッダー・フッターに文字があります",
      "e内容証明では差出人・受取人などが自動で付記されます。ヘッダー・フッターは不要です。",
      ["ヘッダー/フッター部分をダブルクリックして中身を削除する"],
    ));
    f.locations = locs;
  }
}

export function check_footnotes(report: Report, ctx: CheckContext): void {
  const body = ctx.parts[0];
  const locs = Array.from(iterTag(body.root, "w:footnoteReference"), (el) => ctx.location(body, el, undefined, "脚注"));
  locs.push(...Array.from(iterTag(body.root, "w:endnoteReference"), (el) => ctx.location(body, el, undefined, "文末脚注")));
  if (locs.length) {
    const f = report.add(new Finding(
      "FOOTNOTE", "warning", `脚注が ${locs.length} 個あります`,
      "脚注は「文書確認」で表示されないことがあります。",
      ["脚注の内容を本文中に書き、脚注を削除する"],
    ));
    f.locations = locs;
  }
}

export function check_numbering(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const [part, p] of ctx.paragraphs()) {
    if (ctx.styles.paraNumbered(p) && strip(paragraphText(p))) locs.push(ctx.location(part, p));
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "NUMBERING", "warning", `自動の段落番号・箇条書きが ${locs.length} 段落あります`,
      "自動で付く番号や記号は、文字として扱われず表示されないことがあります。",
      ["該当段落を選択 →「ホーム」→「段落番号」/「箇条書き」をオフにし、番号を手入力する"],
    ));
    f.locations = locs.slice(0, 30);
    f.count = locs.length;
  }
}

export function check_misc_info(report: Report, ctx: CheckContext): void {
  let tabs = 0;
  for (const [, p] of ctx.paragraphs()) if (paragraphText(p).includes("\t")) tabs++;
  if (tabs) {
    report.add(new Finding("TABS", "info", `タブ文字を含む段落：${tabs} 段落`,
      "「文書確認」で位置がずれていないか確認してください。"));
  }
  const used = new Set<string>();
  for (const [, p] of ctx.paragraphs()) {
    const sid = ctx.styles.paraStyleId(p);
    if (sid && sid !== ctx.styles.defaultPara) used.add(ctx.styles.name(sid));
  }
  if (used.size) {
    report.add(new Finding("STYLES", "info", `標準以外の段落スタイル：${used.size}種類`,
      sortedStr(used).join("、"), [], { sensitive: true }));
  }
}
