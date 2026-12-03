// 自動修正の本体（文書の XML を書き換える）。Python 版 fixer/engine.py と同じ処理・同じ順序・同じ文面

import { REPLACEMENTS, replaceChars, VARIANT_HINTS } from "../charset.ts";
import {
  collectFields, DocxPackage, fitTextGroups, iterTag, NS, onOff, q, type TextPart, twips, W_R, W_T, W_VAL,
} from "../docx.ts";
import { strip } from "../py.ts";
import { Element, makeElement } from "../xml.ts";
import { normalizeFont, StyleResolver, themeFonts } from "../checks/context.ts";
import { hasTemplateMark } from "../checks/file.ts";
import { DECORATIONS, linkFormatLeft, type Rule, SOFT_DECORATIONS } from "../checks/formatting.ts";
import {
  ALLOWED_FONTS, MERGE_FIELD_KINDS, MIN_MARGINS, minMarginTwips, TEMPLATE_UI_PART, TEMPLATE_UI_REL_TYPE, TEMPLATE_UI_XML,
} from "../checks/rules.ts";
import { FIT_TEXT_REMOVE, FIT_TEXT_SPACES, type FitTextMode, type FixOptions } from "./options.ts";
import { remove, setGroupText, spreadWithSpaces, unwrap, XML_SPACE } from "./xmlOps.ts";

const W_RPR = q("w:rPr");
const W_PPR = q("w:pPr");
const R_NS_PREFIX = `{${NS.r}}`;
const CT = "{http://schemas.openxmlformats.org/package/2006/content-types}";

/** Python の repr()（表示しにくい文字だけの置き換え元を一覧に出すときに使う） */
function pyRepr(s: string): string {
  const quote = s.includes("'") && !s.includes('"') ? '"' : "'";
  let out = quote;
  for (const ch of s) {
    const cp = ch.codePointAt(0)!;
    if (ch === "\\" || ch === quote) out += "\\" + ch;
    else if (ch === "\t") out += "\\t";
    else if (ch === "\n") out += "\\n";
    else if (ch === "\r") out += "\\r";
    else if (ch !== " " && /[\p{Cc}\p{Cf}\p{Cs}\p{Co}\p{Cn}\p{Zl}\p{Zp}\p{Zs}]/u.test(ch)) {
      if (cp < 0x100) out += "\\x" + cp.toString(16).padStart(2, "0");
      else if (cp < 0x10000) out += "\\u" + cp.toString(16).padStart(4, "0");
      else out += "\\U" + cp.toString(16).padStart(8, "0");
    } else out += ch;
  }
  return out + quote;
}

export type FitTextChange = [area: string, before: string, after: string];

export class Fixer {
  pkg: DocxPackage;
  actions: string[];
  actionsRedacted: string[];
  parts: TextPart[];
  styles: Element | null;
  styleChanges = 0;
  fitTextChanges: FitTextChange[] = [];
  circledSeries = false; // ①〜㉑ も (1) の形にそろえるか（fixFile が修正前の本文から決める）

  constructor(pkg: DocxPackage, actions: string[], actionsRedacted: string[]) {
    this.pkg = pkg;
    this.actions = actions;
    this.actionsRedacted = actionsRedacted;
    this.parts = pkg.textParts();
    this.styles = pkg.styles();
  }

  log(label: string, count: number, detail = ""): void {
    if (count) {
      this.actions.push(`${label}：${count}件` + (detail ? `（${detail}）` : ""));
      this.actionsRedacted.push(`${label}：${count}件`);
    }
  }

  note(text: string): void {
    this.actions.push(text);
    this.actionsRedacted.push(text);
  }

  allRoots(includeStyles = false): Element[] {
    const roots = this.parts.map((p) => p.root);
    if (includeStyles && this.styles !== null) roots.push(this.styles);
    return roots;
  }

  /** 本文側の変更は件数に数え、スタイル定義の変更は別に数えて最後にまとめて表示する */
  counted(root: Element): number {
    if (root === this.styles) {
      this.styleChanges += 1;
      return 0;
    }
    return 1;
  }

  run(o: FixOptions, fitTextMode: FitTextMode | null = null): void {
    // 順序に意味がある：変更履歴の反映 → 構造（リンク・フィールド）→ 書式 → 文字
    if (o.revisions) this.fixRevisions();
    if (o.comments) this.fixComments();
    if (o.hyperlinks) this.fixHyperlinks();
    if (o.merge_fields) this.fixMergeFields();
    if (o.fields) {
      this.fixFields((kind) => kind !== "HYPERLINK" && !MERGE_FIELD_KINDS.has(kind), "フィールドを文字に変換");
    }
    if (o.content_controls) this.fixContentControls();
    if (o.hidden_text) this.fixHiddenText();
    if (fitTextMode === FIT_TEXT_SPACES || fitTextMode === FIT_TEXT_REMOVE) this.fixFitText(fitTextMode);
    if (o.distribute) this.fixDistribute();
    if (o.char_spacing) this.fixCharSpacing();
    if (o.east_asian_layout) this.fixEastAsianLayout();
    if (o.special_hyphens) this.fixSpecialHyphens();
    if (o.chars || o.symbols || o.variants) this.fixChars(o.symbols, o.variants, o.chars && this.circledSeries);
    if (o.decorations) this.fixRprItems(DECORATIONS, "文字の装飾を解除");
    if (o.colors) this.fixRprItems(SOFT_DECORATIONS, "文字の色・蛍光ペンを解除");
    if (o.fonts) this.fixFonts();
    if (o.margins) this.fixMargins();
    if (o.template_mark) this.fixTemplateMark();
    this.removeEmptyRuns();
    if (this.styleChanges) {
      this.note(`スタイル定義（段落・文字の書式のひな形）も修正：${this.styleChanges}か所` +
        "（スタイル経由で設定されていた書式も解除するため）");
    }
    if (this.actions.length) {
      this.note("※ ページ数は修正前の記録のままです。修正版を Word で開いて見た目を確認し、" +
        "最終的なページ数は e内容証明の「文書確認」画面で確認してください" +
        "（Word のページ数は、中身が同じでも PC やファイルの状態によって変わることがあります）。");
    }
  }

  // ---- 装飾・フォント・差込フィールド ----
  fixRprItems(table: Rule[], label: string): void {
    let n = 0;
    for (const root of this.allRoots(true)) {
      for (const rpr of Array.from(root.iter(W_RPR))) {
        for (const [tag, , isOn] of table) {
          const el = rpr.find(tag, NS);
          if (el !== null && isOn(el)) {
            remove(el);
            n += this.counted(root); // スタイル・既定書式（docDefaults）も同時に直すが件数には数えない
          }
        }
      }
    }
    this.log(label, n);
  }

  fixFonts(): void {
    const fontsOfTheme = themeFonts(this.pkg.theme());
    const replacement = (name: string) =>
      name.includes("ゴシック") || name.toLowerCase().includes("gothic") ? "ＭＳ ゴシック" : "ＭＳ 明朝";
    let n = 0;
    const roots = this.allRoots(true);
    const numbering = this.pkg.relatedParts("numbering");
    if (numbering.length) {
      const root = this.pkg.xml(numbering[0]);
      if (root !== null) roots.push(root);
    }
    const themeAttr = q("w:eastAsiaTheme");
    const eastAttr = q("w:eastAsia");
    for (const root of roots) {
      for (const rf of root.iter(q("w:rFonts"))) {
        const theme = rf.get(themeAttr);
        const name = theme ? fontsOfTheme.get(theme) : rf.get(eastAttr);
        if (name && !ALLOWED_FONTS.has(normalizeFont(name))) {
          rf.attrib.delete(themeAttr);
          rf.set(eastAttr, replacement(name));
          n += this.counted(root);
        }
      }
    }
    this.log("日本語のフォントを MS明朝/MSゴシック に変更", n);
  }

  /**
   * 公式雛形の印（customUI/customUI14.xml とそれを指す関係）を足す。本文・書式には触れない。
   * 既に別のリボン設定がある文書（マクロ付きの文書など）は、上書きすると元の設定が壊れるので足さない。
   */
  fixTemplateMark(): void {
    const pkg = this.pkg;
    if (hasTemplateMark(pkg)) return;
    const rels = pkg.xml("_rels/.rels");
    const types = pkg.xml("[Content_Types].xml");
    if (rels === null || types === null) return;
    const relEls = rels.findall("rel:Relationship", NS);
    const taken = pkg.has(TEMPLATE_UI_PART) || relEls.some((r) => r.get("Type") === TEMPLATE_UI_REL_TYPE);
    if (taken) {
      this.note("※ 別のリボン設定（customUI）があるため、雛形の印は足していません。" +
        "公式の雛形に本文を貼り付け直してください。");
      return;
    }
    const used = new Set(relEls.map((r) => r.get("Id")));
    let n = 1;
    while (used.has(`rId${n}`)) n += 1;
    const rel = makeElement(`{${NS.rel}}Relationship`, rels);
    rel.set("Id", `rId${n}`);
    rel.set("Type", TEMPLATE_UI_REL_TYPE);
    rel.set("Target", TEMPLATE_UI_PART);
    if (!Array.from(types.iter(CT + "Default")).some((d) => d.get("Extension", "").toLowerCase() === "xml")) {
      const o = makeElement(CT + "Override", types);
      o.set("PartName", "/" + TEMPLATE_UI_PART);
      o.set("ContentType", "application/xml");
    }
    pkg.addPart(TEMPLATE_UI_PART, new TextEncoder().encode(TEMPLATE_UI_XML));
    this.log("公式雛形の印（識別データ）を追加", 1);
  }

  /** 各セクションの余白のうち、規定の最小値に足りないものだけを最小値（雛形と同じ値）にする */
  fixMargins(): void {
    let n = 0;
    const body = this.pkg.xml(this.pkg.mainName)!;
    for (const sect of iterTag(body, "w:sectPr")) {
      const sz = sect.find("w:pgSz", NS);
      const mar = sect.find("w:pgMar", NS);
      if (sz === null || mar === null) continue;
      const landscape = twips(sz.get(q("w:w"))) > twips(sz.get(q("w:h")));
      for (const [edge, mm] of MIN_MARGINS[landscape ? "landscape" : "portrait"]) {
        const need = minMarginTwips(mm);
        if (Math.abs(twips(mar.get(q(`w:${edge}`)))) < need) {
          mar.set(q(`w:${edge}`), String(need));
          n += 1;
        }
      }
    }
    this.log("余白を規定の最小値まで広げる", n);
  }

  fixMergeFields(): void {
    let n = this.fixFields((kind) => MERGE_FIELD_KINDS.has(kind), null);
    const settings = this.pkg.settings();
    if (settings !== null) {
      for (const el of settings.findall("w:mailMerge", NS)) {
        remove(el);
        n += 1;
      }
    }
    this.log("差込フィールドを文字に変換", n);
  }

  // ---- 変更履歴 ----
  fixRevisions(): void {
    let n = 0;
    for (const root of this.allRoots()) {
      for (const tag of ["del", "moveFrom"]) {
        for (const el of Array.from(root.iter(q(`w:${tag}`)))) {
          remove(el);
          n += 1;
        }
      }
      for (const tag of ["ins", "moveTo"]) {
        for (const el of Array.from(root.iter(q(`w:${tag}`)))) {
          if (el.parent !== null && el.parent.tag === W_RPR) remove(el); // 段落記号の変更マーク
          else unwrap(el);
          n += 1;
        }
      }
      for (const tag of ["rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange",
        "tcPrChange", "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge",
        "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"]) {
        for (const el of Array.from(root.iter(q(`w:${tag}`)))) {
          remove(el);
          if (!tag.startsWith("move")) n += 1;
        }
      }
    }
    this.log("変更履歴を反映", n);
    const settings = this.pkg.settings();
    if (settings !== null) {
      for (const el of settings.findall("w:trackRevisions", NS)) {
        if (onOff(el)) {
          remove(el);
          this.note("変更履歴の記録をオフ");
        }
      }
    }
  }

  // ---- コメント ----
  fixComments(): void {
    let n = 0;
    for (const root of this.allRoots()) {
      for (const tag of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
        for (const el of Array.from(root.iter(q(`w:${tag}`)))) {
          remove(el);
          if (tag === "commentReference") n += 1;
        }
      }
    }
    const removed = this.removeRelatedParts(["comments", "commentsExtended", "commentsIds", "commentsExtensible"]);
    if (n || removed) this.note(`コメントを削除：${n}件`);
  }

  private removeRelatedParts(relTypes: string[]): number {
    const main = this.pkg.mainName;
    const relsRoot = this.pkg.xml(DocxPackage.relsName(main));
    const ct = this.pkg.xml("[Content_Types].xml");
    let removed = 0;
    if (relsRoot === null) return 0;
    for (const rel of relsRoot.findall("rel:Relationship", NS)) {
      const type = rel.get("Type", "");
      if (relTypes.includes(type.slice(type.lastIndexOf("/") + 1))) {
        const name = this.pkg.resolveTarget(main, rel.get("Target")!);
        this.pkg.removePart(name);
        relsRoot.remove(rel);
        if (ct !== null) {
          for (const ov of ct.findall("ct:Override", NS)) {
            if (ov.get("PartName", "").replace(/^\/+/, "") === name) ct.remove(ov);
          }
        }
        removed += 1;
      }
    }
    return removed;
  }

  // ---- ハイパーリンク・フィールド ----
  private hyperlinkStyleIds(): Set<string> {
    const ids = new Set<string>();
    if (this.styles !== null) {
      for (const s of this.styles.findall("w:style", NS)) {
        const name = s.find("w:name", NS);
        if (name !== null && ["hyperlink", "followedhyperlink"].includes(name.get(W_VAL, "").toLowerCase())) {
          ids.add(s.get(q("w:styleId")) as string);
        }
      }
    }
    return ids;
  }

  /**
   * リンクの文字から、Hyperlink の文字スタイルと、直接付いた色・下線の指定を外す
   * （Word で「ハイパーリンクの削除」をしたときと同じ）。青字・下線を消すために手で付けた「色：自動」
   * 「下線なし」が残ると、e内容証明のアップロードでエラーになった実例がある（checks/formatting.ts の linkFormatLeft）
   */
  private stripLinkStyle(runs: Iterable<Element>, styleIds: Set<string>): void {
    for (const r of Array.from(runs)) {
      const rpr = r.find("w:rPr", NS);
      if (rpr === null) continue;
      const rs = rpr.find("w:rStyle", NS);
      if (rs !== null && styleIds.has(rs.get(W_VAL) as string)) remove(rs);
      for (const tag of ["w:color", "w:u"]) {
        for (const el of rpr.findall(tag, NS)) remove(el);
      }
    }
  }

  fixHyperlinks(): void {
    const styleIds = this.hyperlinkStyleIds();
    let n = 0;
    for (const part of this.parts) {
      for (const hl of Array.from(part.root.iter(q("w:hyperlink")))) {
        this.stripLinkStyle(hl.iter(W_R), styleIds);
        unwrap(hl);
        n += 1;
      }
      this.removeUnusedHyperlinkRels(part.name, part.root);
    }
    n += this.fixFields((kind) => kind === "HYPERLINK", null, styleIds);
    this.log("ハイパーリンクを解除", n);
    // リンクの外に残っている名残（以前にリンクを解除した文字など）。見た目の変わらない組だけを外す
    let left = 0;
    for (const root of this.allRoots()) {
      for (const r of Array.from(root.iter(W_R))) {
        const pair = linkFormatLeft(r);
        if (pair) {
          for (const el of pair) remove(el);
          left += 1;
        }
      }
    }
    this.log("リンクの名残の書式（下線なし・色：自動）を解除", left);
  }

  private removeUnusedHyperlinkRels(partName: string, root: Element): void {
    const relsRoot = this.pkg.xml(DocxPackage.relsName(partName));
    if (relsRoot === null) return;
    const used = new Set<string>();
    for (const el of root.iter()) for (const [k, v] of el.attrib) if (k.startsWith(R_NS_PREFIX)) used.add(v);
    for (const rel of relsRoot.findall("rel:Relationship", NS)) {
      if (rel.get("Type", "").endsWith("/hyperlink") && !used.has(rel.get("Id") as string)) relsRoot.remove(rel);
    }
  }

  fixFields(predicate: (kind: string) => boolean, label: string | null, stripStyleIds: Set<string> | null = null): number {
    let n = 0;
    for (const part of this.parts) {
      for (const fld of collectFields(part.root)) {
        if (!predicate(fld.kind)) continue;
        if (stripStyleIds !== null && stripStyleIds.size) {
          let runs: Element[] = fld.result.map((t) => t.parent!);
          if (fld.simple !== null) runs = Array.from(fld.simple.iter(W_R));
          this.stripLinkStyle(runs, stripStyleIds);
        }
        if (fld.simple !== null) unwrap(fld.simple);
        else for (const el of [...fld.markers, ...fld.code]) remove(el);
        n += 1;
      }
    }
    if (label) this.log(label, n);
    return n;
  }

  fixContentControls(): void {
    let n = 0;
    for (const root of this.allRoots()) {
      // 内側から外していく
      for (const sdt of Array.from(root.iter(q("w:sdt"))).reverse()) {
        const content = sdt.find("w:sdtContent", NS);
        unwrap(sdt, content !== null ? content.children.slice() : []);
        n += 1;
      }
    }
    this.log("入力枠（コンテンツコントロール）を解除", n);
  }

  // ---- 書式 ----
  fixHiddenText(): void {
    let n = 0;
    for (const root of this.allRoots()) {
      for (const r of Array.from(root.iter(W_R))) {
        if (onOff(r.find("w:rPr/w:vanish", NS)) && r.find("w:fldChar", NS) === null) {
          if (strip(r.findall("w:t", NS).map((t) => t.text ?? "").join(""))) n += 1;
          remove(r);
        }
      }
    }
    this.log("隠し文字を削除", n);
  }

  /** 文字の均等割り付けを直す。同じ均等割り付け（w:fitText の w:id が同じ）の連続した run をまとめて扱う */
  fixFitText(mode: FitTextMode): void {
    const styles = new StyleResolver(this.styles, this.pkg.theme());
    let n = 0;
    for (const part of this.parts) {
      for (const p of Array.from(part.root.iter(q("w:p")))) {
        for (const group of fitTextGroups(p)) {
          const fit = group[0].find("w:rPr/w:fitText", NS)!;
          const before = group.map((r) => r.findall("w:t", NS).map((t) => t.text ?? "").join("")).join("");
          let after = before;
          if (mode === FIT_TEXT_SPACES && before) {
            const size = styles.fontSizePt(group[0]);
            const width = fit.get(W_VAL) ? twips(fit.get(W_VAL)) / (size * 20) : 0;
            after = spreadWithSpaces(before, width);
          }
          for (const r of group) {
            for (const tag of ["w:fitText", "w:spacing"]) {
              // Word は文字の均等割り付けに文字間隔（w:spacing）を付けて幅を合わせるので、一緒に外す
              const el = r.find(`w:rPr/${tag}`, NS);
              if (el !== null) remove(el);
            }
          }
          if (after !== before) setGroupText(group, after);
          if (strip(before)) this.fitTextChanges.push([part.area, before, after]);
          n += 1;
        }
      }
    }
    if (this.styles !== null) {
      // スタイルに設定された文字の均等割り付け（まれ）は外すだけ
      for (const el of Array.from(this.styles.iter(q("w:fitText")))) {
        remove(el);
        this.counted(this.styles);
      }
    }
    const label = mode === FIT_TEXT_SPACES ? "文字の均等割り付けを全角スペースに置き換え" : "文字の均等割り付けを解除";
    this.log(label, n);
    if (n) this.note("※ 均等割り付けを直した箇所は、項目名の位置がそろっているか必ず確認してください。");
  }

  /** 段落の配置が「均等割り付け」のものを「両端揃え」にする */
  fixDistribute(): void {
    let n = 0;
    for (const root of this.allRoots(true)) {
      for (const jc of root.iter(q("w:jc"))) {
        if (jc.parent!.tag === W_PPR && ["distribute", "thaiDistribute"].includes(jc.get(W_VAL) as string)) {
          jc.set(W_VAL, "both");
          n += this.counted(root);
        }
      }
    }
    this.log("段落の均等割り付けを両端揃えに変更", n);
  }

  fixCharSpacing(): void {
    let n = 0;
    for (const root of this.allRoots(true)) {
      for (const rpr of root.iter(W_RPR)) {
        if (rpr.find("w:fitText", NS) !== null) continue; // 文字の均等割り付けに付随する文字間隔は、均等割り付けの直し方に従う
        for (const [tag, normal] of [["w", "100"], ["spacing", "0"]]) {
          const el = rpr.find(`w:${tag}`, NS);
          if (el !== null && el.get(W_VAL) !== normal) {
            remove(el);
            n += this.counted(root);
          }
        }
      }
    }
    this.log("文字幅・文字間隔を標準に戻す", n);
  }

  fixEastAsianLayout(): void {
    let n = 0;
    for (const root of this.allRoots(true)) {
      for (const el of Array.from(root.iter(q("w:eastAsianLayout")))) {
        remove(el);
        n += this.counted(root);
      }
      for (const ruby of Array.from(root.iter(q("w:ruby")))) {
        const outer = ruby.parent; // ルビを含む w:r
        const base = ruby.find("w:rubyBase", NS);
        const baseRuns = base !== null ? base.children.slice() : [];
        if (outer !== null && outer.tag === W_R) unwrap(outer, baseRuns);
        else unwrap(ruby, baseRuns);
        n += 1;
      }
    }
    this.log("ルビ・縦中横・組み文字を解除", n);
  }

  // ---- 文字 ----
  fixSpecialHyphens(): void {
    let n = 0;
    for (const root of this.allRoots()) {
      for (const el of Array.from(root.iter(q("w:noBreakHyphen")))) {
        const t = makeElement(W_T);
        t.text = "-";
        el.parent!.replace(el, t);
        n += 1;
      }
      for (const el of Array.from(root.iter(q("w:softHyphen")))) {
        remove(el);
        n += 1;
      }
    }
    this.log("特殊なハイフンを置き換え", n);
  }

  fixChars(includeSymbols = false, includeVariants = false, includeCircled = false): void {
    const total = new Map<string, number>();
    for (const root of this.allRoots()) {
      for (const t of root.iter(W_T)) {
        if (!t.text) continue;
        const [neu, counts] = replaceChars(t.text, includeSymbols, includeVariants, includeCircled);
        if (counts.size) {
          t.text = neu;
          if (neu !== strip(neu)) t.set(XML_SPACE, "preserve");
          for (const [k, v] of counts) total.set(k, (total.get(k) ?? 0) + v);
        }
      }
    }
    const chars = new Map(Array.from(total).filter(([k]) => REPLACEMENTS.has(k)));
    const variants = new Map(Array.from(total).filter(([k]) => !REPLACEMENTS.has(k)));
    this.logReplaced("環境依存文字を置き換え", chars, REPLACEMENTS);
    this.logReplaced("β：異体字を置き換え（氏名・地名の表記を確認してください）", variants, VARIANT_HINTS);
  }

  private logReplaced(label: string, counts: Map<string, number>, table: Map<string, string>): void {
    if (!counts.size) return;
    const keys = Array.from(counts.keys());
    const detail = keys.slice(0, 10)
      .map((k) => `${strip(k) ? k : pyRepr(k)}→${table.get(k)}`)
      .join("、");
    let sum = 0;
    for (const v of counts.values()) sum += v;
    this.log(label, sum, detail + (keys.length > 10 ? " ほか" : ""));
  }

  removeEmptyRuns(): void {
    for (const root of this.allRoots()) {
      for (const r of Array.from(root.iter(W_R))) {
        if (r.children.every((child) => child.tag === W_RPR)) remove(r);
      }
    }
  }
}
