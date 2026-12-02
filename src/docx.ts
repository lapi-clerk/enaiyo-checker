// docx（Office Open XML）パッケージの読み取りと共通ヘルパー（Python 版 docx_package.py と同じ）

import { chars, pyFloat, PyValueError, splitWs, strip } from "./py.ts";
import { decodeXml, Element, parseXml, qname, serializeXml } from "./xml.ts";
import { BadZipFile, readZip, writeZip, type ZipEntry } from "./zip.ts";

export const NS: Record<string, string> = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  ep: "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
  v: "urn:schemas-microsoft-com:vml",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  cp: "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
};

/** 'w:p' → '{namespace}p' */
export function q(tag: string): string {
  return qname(tag, NS, true);
}

export const W_P = q("w:p");
export const W_R = q("w:r");
export const W_T = q("w:t");
export const W_TAB = q("w:tab");
export const W_BR = q("w:br");
export const W_VAL = q("w:val");
const MC_FALLBACK = q("mc:Fallback");

/** 本文と同じ扱いでテキストを検査するパーツの種類と表示名 */
const TEXT_PART_TYPES: [string, string][] = [
  ["header", "ヘッダー"],
  ["footer", "フッター"],
  ["footnotes", "脚注"],
  ["endnotes", "文末脚注"],
];

/** Strict Open XML 形式の名前空間 → 通常（Transitional）形式の名前空間（検査のための読み替え専用） */
const STRICT_NAMESPACES: [string, string][] = [
  ["http://purl.oclc.org/ooxml/wordprocessingml/main", NS.w],
  ["http://purl.oclc.org/ooxml/officeDocument/relationships", NS.r],
  ["http://purl.oclc.org/ooxml/officeDocument/math", "http://schemas.openxmlformats.org/officeDocument/2006/math"],
  ["http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing", NS.wp],
  ["http://purl.oclc.org/ooxml/drawingml/main", NS.a],
  ["http://purl.oclc.org/ooxml/drawingml/picture", NS.pic],
  ["http://purl.oclc.org/ooxml/officeDocument/extendedProperties", NS.ep],
];
const STRICT_MARKER = new TextEncoder().encode("http://purl.oclc.org/ooxml/");

export class NotDocxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "NotDocxError";
  }
}

/** テキストを含む XML パーツ（本文・ヘッダー・フッター・脚注） */
export interface TextPart {
  name: string; // zip 内のパス（word/document.xml など）
  area: string; // 表示名（本文・ヘッダーなど）
  root: Element;
}

export type Rel = [id: string, type: string, target: string, mode: string];

function bytesInclude(hay: Uint8Array, needle: Uint8Array): boolean {
  const first = needle[0];
  outer: for (let i = hay.indexOf(first); i >= 0 && i <= hay.length - needle.length; i = hay.indexOf(first, i + 1)) {
    for (let k = 1; k < needle.length; k++) if (hay[i + k] !== needle[k]) continue outer;
    return true;
  }
  return false;
}

/** posixpath.normpath */
export function normpath(path: string): string {
  if (!path) return ".";
  const absolute = path.startsWith("/");
  const out: string[] = [];
  for (const comp of path.split("/")) {
    if (comp === "" || comp === ".") continue;
    if (comp !== ".." || (!absolute && !out.length) || (out.length && out[out.length - 1] === "..")) out.push(comp);
    else if (out.length) out.pop();
  }
  const s = (absolute ? "/" : "") + out.join("/");
  return s || ".";
}

function dirname(p: string): string {
  const i = p.lastIndexOf("/");
  return i < 0 ? "" : p.slice(0, i);
}

function joinPath(a: string, b: string): string {
  if (b.startsWith("/")) return b;
  if (!a) return b;
  return a.endsWith("/") ? a + b : `${a}/${b}`;
}

function lstripSlash(s: string): string {
  return s.replace(/^\/+/, "");
}

// Word が書き出す XML 宣言と同じ形（二重引用符・CR+LF）。Python 版の WORD_XML_DECLARATION
const WORD_XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

export class DocxPackage {
  readonly size: number;
  private raw: Map<string, Uint8Array>;
  private dates = new Map<string, [number, number]>();
  private cache = new Map<string, Element>();
  readonly isStrict: boolean;
  readonly mainName: string;

  private constructor(raw: Map<string, Uint8Array>, size: number) {
    this.raw = raw;
    this.size = size;
    this.isStrict = Array.from(raw.entries()).some(
      ([name, data]) => (name.endsWith(".xml") || name.endsWith(".rels")) && bytesInclude(data, STRICT_MARKER),
    );
    const main = this.findMainDocument();
    if (main === null) throw new NotDocxError("word/document.xml が見つかりません");
    this.mainName = main;
  }

  static async open(bytes: Uint8Array): Promise<DocxPackage> {
    let entries;
    try {
      entries = await readZip(bytes);
    } catch (e) {
      if (e instanceof BadZipFile) throw new NotDocxError(e.message);
      throw e;
    }
    const raw = new Map<string, Uint8Array>();
    const dates = new Map<string, [number, number]>();
    for (const { name, data, dosTime, dosDate } of entries) {
      raw.set(name, data);
      if (dosTime !== undefined && dosDate !== undefined) dates.set(name, [dosTime, dosDate]);
    }
    const pkg = new DocxPackage(raw, bytes.length);
    pkg.dates = dates;
    return pkg;
  }

  // ---- 書き込み（自動修正。Python 版 DocxPackage の add_part・remove_part・save） ----

  /** 新しいパーツ（バイト列）を足す。既にあるときはエラー */
  addPart(name: string, data: Uint8Array): void {
    if (this.raw.has(name)) throw new Error(`${name} は既にあります`);
    this.raw.set(name, data);
  }

  /** パーツとそのリレーションシップのパーツを取り除く */
  removePart(name: string): void {
    for (const n of [name, DocxPackage.relsName(name)]) {
      this.raw.delete(n);
      this.cache.delete(n);
      this.dates.delete(n);
    }
  }

  /**
   * 読み込んだパーツを書き出す。内容が変わっていなければ元のバイト列をそのまま使い、
   * 変わっていれば Word と同じ書き方（XML 宣言の二重引用符と CR+LF）で書き出す（Python 版の _serialize と同じ）。
   */
  private serialize(name: string): Uint8Array {
    const root = this.cache.get(name)!;
    const original = this.raw.get(name)!;
    const now = serializeXml(root);
    let unchanged = false;
    try {
      unchanged = now === serializeXml(parseXml(decodeXml(original)));
    } catch {
      unchanged = false;
    }
    if (unchanged) return original;
    return new TextEncoder().encode(WORD_XML_DECLARATION + now);
  }

  /** docx（zip）のバイト列にする。[Content_Types].xml を先頭にする（Office の慣例） */
  async save(): Promise<Uint8Array> {
    if (this.isStrict) throw new Error("Strict Open XML 形式の文書は自動修正の対象外です");
    const names = Array.from(this.raw.keys());
    const order = [...names.filter((n) => n === "[Content_Types].xml"), ...names.filter((n) => n !== "[Content_Types].xml")];
    const entries: ZipEntry[] = order.map((name) => {
      const data = this.cache.has(name) ? this.serialize(name) : this.raw.get(name)!;
      const d = this.dates.get(name);
      return d ? { name, data, dosTime: d[0], dosDate: d[1] } : { name, data };
    });
    return writeZip(entries);
  }

  names(): string[] {
    return Array.from(this.raw.keys());
  }

  has(name: string): boolean {
    return this.raw.has(name);
  }

  /** パーツの中身（バイト列）。なければ null */
  data(name: string): Uint8Array | null {
    return this.raw.get(name) ?? null;
  }

  /** パーツを要素として返す（なければ null） */
  xml(name: string): Element | null {
    const hit = this.cache.get(name);
    if (hit) return hit;
    const data = this.raw.get(name);
    if (data === undefined) return null;
    let text = decodeXml(data);
    if (this.isStrict) {
      for (const [strict, transitional] of STRICT_NAMESPACES) text = text.split(strict).join(transitional);
    }
    const root = parseXml(text);
    this.cache.set(name, root);
    return root;
  }

  private findMainDocument(): string | null {
    const rootRels = this.xml("_rels/.rels");
    if (rootRels !== null) {
      for (const rel of rootRels.findall("rel:Relationship", NS)) {
        if (rel.get("Type", "").endsWith("/officeDocument")) return lstripSlash(rel.get("Target")!);
      }
    }
    return this.raw.has("word/document.xml") ? "word/document.xml" : null;
  }

  static relsName(partName: string): string {
    const i = partName.lastIndexOf("/");
    const d = i < 0 ? "" : partName.slice(0, i);
    const f = i < 0 ? partName : partName.slice(i + 1);
    return joinPath(joinPath(d, "_rels"), f + ".rels");
  }

  /** パーツのリレーションシップ一覧 [Id, Type末尾, Target, TargetMode] */
  rels(partName: string): Rel[] {
    const root = this.xml(DocxPackage.relsName(partName));
    if (root === null) return [];
    return root.findall("rel:Relationship", NS).map((rel) => {
      const type = rel.get("Type", "");
      return [rel.get("Id") as string, type.slice(type.lastIndexOf("/") + 1), rel.get("Target", ""), rel.get("TargetMode", "")];
    });
  }

  resolveTarget(partName: string, target: string): string {
    if (target.startsWith("/")) return lstripSlash(target);
    return normpath(joinPath(dirname(partName), target));
  }

  relatedParts(relType: string): string[] {
    return this.rels(this.mainName)
      .filter(([, t, , mode]) => t === relType && mode !== "External")
      .map(([, , target]) => this.resolveTarget(this.mainName, target));
  }

  /** 本文 → ヘッダー → フッター → 脚注 の順に TextPart を返す */
  textParts(): TextPart[] {
    const parts: TextPart[] = [{ name: this.mainName, area: "本文", root: this.xml(this.mainName)! }];
    for (const [relType, area] of TEXT_PART_TYPES) {
      const names = Array.from(new Set(this.relatedParts(relType))).sort(cmpCodeUnits);
      for (const name of names) {
        const root = this.xml(name);
        if (root !== null) parts.push({ name, area, root });
      }
    }
    return parts;
  }

  theme(): Element | null {
    const names = this.relatedParts("theme");
    return names.length ? this.xml(names[0]) : null;
  }

  private rootRelTarget(suffix: string): Element | null {
    const rootRels = this.xml("_rels/.rels");
    if (rootRels === null) return null;
    for (const rel of rootRels.findall("rel:Relationship", NS)) {
      if (rel.get("Type", "").endsWith(suffix)) return this.xml(lstripSlash(rel.get("Target")!));
    }
    return null;
  }

  customProperties(): Element | null {
    return this.rootRelTarget("/custom-properties");
  }

  appProperties(): Element | null {
    return this.rootRelTarget("/extended-properties");
  }

  styles(): Element | null {
    const names = this.relatedParts("styles");
    return names.length ? this.xml(names[0]) : null;
  }

  settings(): Element | null {
    const names = this.relatedParts("settings");
    return names.length ? this.xml(names[0]) : null;
  }
}

function cmpCodeUnits(a: string, b: string): number {
  // パーツ名は ASCII なので、符号位置の順と同じ
  return a < b ? -1 : a > b ? 1 : 0;
}

// ---- 要素ヘルパー -----------------------------------------------------------

export function localName(el: Element): string {
  return el.localName;
}

/** mc:Fallback 内（互換用の重複コンテンツ）なら true */
export function inFallback(el: Element): boolean {
  for (const a of el.iterancestors()) if (a.tag === MC_FALLBACK) return true;
  return false;
}

/** 互換用の重複（mc:Fallback）を除いて要素を列挙 */
export function* iterTag(root: Element, tag: string): Generator<Element> {
  for (const el of root.iter(tag.includes(":") ? q(tag) : tag)) {
    if (!inFallback(el)) yield el;
  }
}

const UNITS_TO_TWIPS: [string, number][] = [
  ["mm", 1440 / 25.4],
  ["cm", 1440 / 2.54],
  ["in", 1440],
  ["pt", 20],
  ["pc", 240],
  ["pi", 240],
];

/** 長さの属性値を twip（1/20pt）にする。Strict 形式の「1.5cm」のような単位付きの値にも対応 */
export function twips(value: string | null | undefined, fallback = 0): number {
  if (value === null || value === undefined) return fallback;
  const v = strip(value);
  try {
    return pyFloat(v);
  } catch (e) {
    if (!(e instanceof PyValueError)) throw e;
  }
  for (const [unit, factor] of UNITS_TO_TWIPS) {
    if (v.endsWith(unit)) return pyFloat(v.slice(0, -unit.length)) * factor;
  }
  throw new PyValueError(`長さの値を解釈できません: ${v}`);
}

export function nearestParagraph(el: Element): Element | null {
  if (el.tag === W_P) return el;
  for (const a of el.iterancestors(W_P)) return a;
  return null;
}

/** 段落の表示テキスト（入れ子のテキストボックス内の段落は除く） */
export function paragraphText(p: Element): string {
  let out = "";
  for (const el of p.iter(W_T, W_TAB, W_BR)) {
    if (nearestParagraph(el) !== p || inFallback(el)) continue;
    if (el.tag === W_T) out += el.text ?? "";
    else if (el.tag === W_TAB) out += "\t";
    else out += "\n";
  }
  return out;
}

/** Word のフィールド（ハイパーリンク・ページ番号・目次など） */
export class Field {
  instr: string;
  simple: Element | null;
  markers: Element[] = [];
  code: Element[] = []; // フィールドコード部分の要素（自動修正で削除する）
  result: Element[] = [];
  state: "code" | "result" = "code";

  constructor(instr = "", simple: Element | null = null) {
    this.instr = instr;
    this.simple = simple;
  }

  get kind(): string {
    const words = splitWs(this.instr);
    return words.length ? words[0].toUpperCase() : "";
  }

  get anchor(): Element | null {
    return this.simple !== null ? this.simple : this.markers.length ? this.markers[0] : null;
  }

  get resultText(): string {
    if (this.simple !== null) return Array.from(this.simple.iter(W_T), (t) => t.text ?? "").join("");
    return this.result.map((t) => t.text ?? "").join("");
  }
}

const W_FLDSIMPLE = q("w:fldSimple");
const W_RPR = q("w:rPr");
const W_FLDCHAR = q("w:fldChar");
const W_INSTRTEXT = q("w:instrText");

/** パーツ内のフィールドを列挙する（入れ子にも対応） */
export function collectFields(root: Element): Field[] {
  const fields: Field[] = [];
  const stack: Field[] = [];
  for (const el of root.iter(W_FLDSIMPLE, W_R)) {
    if (inFallback(el)) continue;
    if (el.tag === W_FLDSIMPLE) {
      fields.push(new Field(el.get(q("w:instr"), ""), el));
      continue;
    }
    for (const child of el.children) {
      const tag = child.tag;
      if (tag === W_RPR) continue;
      // コード部分にある要素は（入れ子のフィールドも含めて）すべて削除対象
      for (const f of stack) if (f.state === "code") f.code.push(child);
      if (tag === W_FLDCHAR) {
        const kind = child.get(q("w:fldCharType"));
        if (kind === "begin") {
          const f = new Field();
          f.markers.push(child);
          stack.push(f);
          fields.push(f);
        } else if (kind === "separate" && stack.length) {
          stack[stack.length - 1].markers.push(child);
          stack[stack.length - 1].state = "result";
        } else if (kind === "end" && stack.length) {
          stack.pop()!.markers.push(child);
        }
      } else if (tag === W_INSTRTEXT) {
        if (stack.length) stack[stack.length - 1].instr += child.text ?? "";
      } else if (tag === W_T && stack.length && stack[stack.length - 1].state === "result") {
        stack[stack.length - 1].result.push(child);
      }
    }
  }
  return fields;
}

/** 段落の中で、同じ文字の均等割り付けに属する連続した run のまとまり */
export function fitTextGroups(p: Element): Element[][] {
  const groups: Element[][] = [];
  let current: Element[] = [];
  let currentId: string | undefined | null = null;
  for (const r of p.iter(W_R)) {
    let owner: Element | null = null;
    for (const a of r.iterancestors(W_P)) {
      owner = a;
      break;
    }
    if (owner !== p) continue;
    const fit = r.find("w:rPr/w:fitText", NS);
    if (fit === null) {
      if (current.length) groups.push(current);
      current = [];
      currentId = null;
      continue;
    }
    const fid = fit.get(q("w:id"));
    if (current.length && (fid === undefined || fid !== currentId)) {
      groups.push(current);
      current = [];
    }
    current.push(r);
    currentId = fid;
  }
  if (current.length) groups.push(current);
  return groups;
}

export function runText(r: Element): string {
  return r.findall("w:t", NS).map((t) => t.text ?? "").join("");
}

/** w:b / w:vanish などの ON/OFF プロパティの値 */
export function onOff(el: Element | null, fallback = true): boolean {
  if (el === null) return false;
  const val = el.get(W_VAL);
  if (val === undefined) return fallback;
  return !["0", "false", "off"].includes(val.toLowerCase());
}

/** 要素の位置を表示用の区分にする */
export function areaOf(el: Element, partArea: string): string {
  let inTextbox = false;
  let inTable = false;
  for (const a of el.iterancestors()) {
    if (a.localName === "txbxContent" || a.localName === "textbox") inTextbox = true;
    else if (a.localName === "tc") inTable = true;
  }
  if (inTextbox) return partArea !== "本文" ? `${partArea}・テキストボックス内` : "テキストボックス内";
  if (inTable) return partArea !== "本文" ? `${partArea}・表の中` : "表の中";
  return partArea;
}

export function shorten(text: string, limit = 40): string {
  const t = chars(strip(text.replace(/\t/g, "→").replace(/\n/g, "↵")));
  return t.length <= limit ? t.join("") : t.slice(0, limit).join("") + "…";
}

/** text[index:index+length] の前後を切り出して「…前［対象］後…」にする（位置は文字単位） */
export function around(text: string[], index: number, length = 1, width = 12): string {
  const start = Math.max(0, index - width);
  const end = Math.min(text.length, index + length + width);
  let s =
    text.slice(start, index).join("") +
    "［" +
    text.slice(index, index + length).join("") +
    "］" +
    text.slice(index + length, end).join("");
  s = s.replace(/\t/g, "→").replace(/\n/g, "↵");
  return (start > 0 ? "…" : "") + s + (end < text.length ? "…" : "");
}
