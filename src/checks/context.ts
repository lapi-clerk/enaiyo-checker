// 検査の共通部品：文書の走査と、スタイル・テーマから引き継いだ書式の解決（Python 版 checks/context.py）

import {
  areaOf, DocxPackage, iterTag, nearestParagraph, NS, paragraphText, q, shorten, type TextPart, W_VAL,
} from "../docx.ts";
import { Location } from "../model.ts";
import { codePoint, isEawFWA, isEawH, pyInt } from "../py.ts";
import { Element } from "../xml.ts";

export class CheckContext {
  pkg: DocxPackage;
  parts: TextPart[];
  styles: StyleResolver;

  constructor(pkg: DocxPackage) {
    this.pkg = pkg;
    this.parts = pkg.textParts();
    this.styles = new StyleResolver(pkg.styles(), pkg.theme());
  }

  /** [part, run] を列挙（互換用の重複は除く） */
  *runs(): Generator<[TextPart, Element]> {
    for (const part of this.parts) for (const r of iterTag(part.root, "w:r")) yield [part, r];
  }

  *paragraphs(): Generator<[TextPart, Element]> {
    for (const part of this.parts) for (const p of iterTag(part.root, "w:p")) yield [part, p];
  }

  /** snippet を省略（undefined）すると、要素を含む段落の文字を使う */
  location(part: TextPart, el: Element | null, snippet?: string, detail = ""): Location {
    if (snippet === undefined) {
      const p = el === null ? null : nearestParagraph(el);
      snippet = p !== null ? shorten(paragraphText(p)) : "";
    }
    if (el === null) throw new TypeError("要素がありません");
    return new Location(areaOf(el, part.area), snippet, detail);
  }
}

/** スタイルの継承をたどってフォントサイズ・配置などを求める */
export class StyleResolver {
  byId = new Map<string | undefined, Element>();
  defaultPara: string | undefined | null = null;
  defaultSz: number | null = null;
  defaultsRpr: Element | null = null;
  themeFonts: Map<string, string | null>;

  constructor(root: Element | null, theme: Element | null = null) {
    this.themeFonts = themeFonts(theme);
    if (root === null) return;
    this.defaultsRpr = root.find("w:docDefaults/w:rPrDefault/w:rPr", NS);
    for (const s of root.findall("w:style", NS)) {
      const sid = s.get(q("w:styleId"));
      this.byId.set(sid, s);
      const def = s.get(q("w:default"));
      if (s.get(q("w:type")) === "paragraph" && (def === "1" || def === "true" || def === "on")) this.defaultPara = sid;
    }
    const sz = root.find("w:docDefaults/w:rPrDefault/w:rPr/w:sz", NS);
    if (sz !== null) this.defaultSz = pyInt(sz.get(W_VAL));
  }

  *chain(sid: string | undefined | null): Generator<Element> {
    const seen = new Set<string>();
    while (sid && this.byId.has(sid) && !seen.has(sid)) {
      seen.add(sid);
      const s = this.byId.get(sid)!;
      yield s;
      const based = s.find("w:basedOn", NS);
      sid = based !== null ? based.get(W_VAL) : null;
    }
  }

  findInChain(sid: string | undefined | null, xpath: string): Element | null {
    for (const s of this.chain(sid)) {
      const el = s.find(xpath, NS);
      if (el !== null) return el;
    }
    return null;
  }

  paraStyleId(p: Element | null): string | undefined | null {
    const ps = p !== null ? p.find("w:pPr/w:pStyle", NS) : null;
    return ps !== null ? ps.get(W_VAL) : this.defaultPara;
  }

  name(sid: string): string {
    const s = this.byId.get(sid);
    if (s === undefined) return sid || "";
    const n = s.find("w:name", NS);
    return n !== null ? (n.get(W_VAL) as string) : sid;
  }

  fontSizePt(r: Element): number {
    let el = r.find("w:rPr/w:sz", NS);
    if (el === null) {
      const rs = r.find("w:rPr/w:rStyle", NS);
      if (rs !== null) el = this.findInChain(rs.get(W_VAL), "w:rPr/w:sz");
    }
    if (el === null) el = this.findInChain(this.paraStyleId(nearestParagraph(r)), "w:rPr/w:sz");
    if (el !== null) return pyInt(el.get(W_VAL)) / 2;
    if (this.defaultSz !== null) return this.defaultSz / 2;
    return 10.0; // Word の既定値
  }

  /** 文字書式の要素を、直接書式 → 文字スタイル → 段落スタイル → 既定 の順に探す */
  effectiveRpr(r: Element, tag: string): Element | null {
    let el = r.find(`w:rPr/${tag}`, NS);
    if (el !== null) return el;
    const rs = r.find("w:rPr/w:rStyle", NS);
    if (rs !== null) {
      el = this.findInChain(rs.get(W_VAL), `w:rPr/${tag}`);
      if (el !== null) return el;
    }
    el = this.findInChain(this.paraStyleId(nearestParagraph(r)), `w:rPr/${tag}`);
    if (el !== null) return el;
    return this.defaultsRpr !== null ? this.defaultsRpr.find(tag, NS) : null;
  }

  private *rfontsChain(r: Element): Generator<Element | null> {
    yield r.find("w:rPr/w:rFonts", NS);
    const rs = r.find("w:rPr/w:rStyle", NS);
    if (rs !== null) for (const s of this.chain(rs.get(W_VAL))) yield s.find("w:rPr/w:rFonts", NS);
    for (const s of this.chain(this.paraStyleId(nearestParagraph(r)))) yield s.find("w:rPr/w:rFonts", NS);
    if (this.defaultsRpr !== null) yield this.defaultsRpr.find("w:rFonts", NS);
  }

  /** 実際に使われるフォント名。slot は eastAsia（日本語）/ ascii（英数字）/ hAnsi（その他の欧文） */
  fontName(r: Element, slot: string): string | null {
    for (const rf of this.rfontsChain(r)) {
      if (rf === null) continue;
      const theme = rf.get(q(`w:${slot}Theme`));
      if (theme) {
        const v = this.themeFonts.get(theme);
        return v === undefined ? null : v;
      }
      const name = rf.get(q(`w:${slot}`));
      if (name) return name;
    }
    return null;
  }

  paraAlignment(p: Element): string | null {
    let jc = p.find("w:pPr/w:jc", NS);
    if (jc === null) jc = this.findInChain(this.paraStyleId(p), "w:pPr/w:jc");
    return jc !== null ? (jc.get(W_VAL) ?? null) : null;
  }

  paraNumbered(p: Element): boolean {
    if (p.find("w:pPr/w:numPr", NS) !== null) {
      const num = p.find("w:pPr/w:numPr/w:numId", NS);
      return num === null || num.get(W_VAL) !== "0";
    }
    const el = this.findInChain(this.paraStyleId(p), "w:pPr/w:numPr/w:numId");
    return el !== null && el.get(W_VAL) !== "0";
  }
}

/** テーマのフォント（minorEastAsia → ＭＳ 明朝 など） */
export function themeFonts(theme: Element | null): Map<string, string | null> {
  const fonts = new Map<string, string | null>();
  if (theme === null) return fonts;
  for (const kind of ["major", "minor"]) {
    const block = theme.find(`.//a:${kind}Font`, NS);
    if (block === null) continue;
    const latin = block.find("a:latin", NS);
    const ea = block.find("a:ea", NS);
    const jpan = block.find("a:font[@script='Jpan']", NS);
    const eaName = (ea !== null ? ea.get("typeface") : "") || (jpan !== null ? jpan.get("typeface") : "");
    const latinName = latin !== null ? latin.get("typeface") : "";
    fonts.set(`${kind}EastAsia`, eaName || null);
    for (const slot of ["HAnsi", "Ascii", "Bidi"]) fonts.set(`${kind}${slot}`, latinName || null);
  }
  return fonts;
}

export function normalizeFont(name: string | null | undefined): string {
  return (name || "").normalize("NFKC").replace(/ /g, "").toLowerCase();
}

/** 文字にどのフォント設定（日本語用・英数字用）が使われるか */
export function fontSlot(ch: string, hint: string | null | undefined = null): string {
  if (isEawFWA(ch) || isEawH(ch)) return "eastAsia";
  if (codePoint(ch) < 128) return "ascii";
  return hint === "eastAsia" ? "eastAsia" : "hAnsi";
}
