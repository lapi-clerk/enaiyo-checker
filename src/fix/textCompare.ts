// 本文の比較：自動修正で意図しない文字が失われていないかを確かめる（Python 版 text_compare.py と同じ）
//
// 文字の並び順ではなく「どの文字が何回出てくるか」で比べる。改ページや段落の分かれ方が変わっても、
// 文字そのものが減っていなければ「変化なし」と判定できる。

import { collectFields, DocxPackage, inFallback, iterTag, NS, onOff, q, W_P, W_R, W_T } from "../docx.ts";
import { cmpStr, isSpace, strip } from "../py.ts";
import { Element } from "../xml.ts";

export interface TextOptions {
  skipHidden?: boolean;
  skipRuby?: boolean;
  skipMoved?: boolean;
  transform?: ((text: string) => string) | null;
}

const W_RT = q("w:rt");
const W_MOVEFROM = q("w:moveFrom");
const W_DEL = q("w:del");

function firstAncestor(el: Element, tag: string): Element | null {
  for (const a of el.iterancestors(tag)) return a;
  return null;
}

/** 本文・ヘッダー・フッター・脚注の表示テキストを段落ごとに返す */
export function documentText(pkg: DocxPackage, o: TextOptions = {}): string[] {
  const paragraphs: string[] = [];
  for (const part of pkg.textParts()) {
    const fieldCode = new Set<Element>();
    for (const fld of collectFields(part.root)) for (const el of fld.code) fieldCode.add(el);
    for (const p of iterTag(part.root, "w:p")) {
      const chunks: string[] = [];
      for (const t of p.iter(W_T)) {
        if (inFallback(t) || fieldCode.has(t)) continue;
        if (firstAncestor(t, W_P) !== p) continue; // 入れ子のテキストボックス内の段落は、その段落の側で数える
        const ancestors = new Set(Array.from(t.iterancestors(), (a) => a.tag));
        if (o.skipRuby && ancestors.has(W_RT)) continue;
        if (o.skipMoved && (ancestors.has(W_MOVEFROM) || ancestors.has(W_DEL))) continue;
        if (o.skipHidden) {
          const run = firstAncestor(t, W_R);
          // 自動修正（fixHiddenText）と同じ条件：直接の隠し文字設定があり、フィールドの区切りを含まない run
          if (run !== null && onOff(run.find("w:rPr/w:vanish", NS)) && run.find("w:fldChar", NS) === null) continue;
        }
        chunks.push(t.text ?? "");
      }
      // 置き換えは段落単位で再現する（半角カナの濁点が別の run に分かれていても正しく合成されるように）
      const text = chunks.join("");
      paragraphs.push(o.transform ? o.transform(text) : text);
    }
  }
  return paragraphs;
}

function counter(paragraphs: string[]): Map<string, number> {
  const c = new Map<string, number>();
  for (const text of paragraphs) for (const ch of text) if (!isSpace(ch)) c.set(ch, (c.get(ch) ?? 0) + 1);
  return c;
}

/** Counter の a - b（正の数だけ残す） */
function subtract(a: Map<string, number>, b: Map<string, number>): Map<string, number> {
  const out = new Map<string, number>();
  for (const [k, v] of a) {
    const d = v - (b.get(k) ?? 0);
    if (d > 0) out.set(k, d);
  }
  return out;
}

function total(c: Map<string, number>): number {
  let n = 0;
  for (const v of c.values()) n += v;
  return n;
}

function elements(c: Map<string, number>): string {
  const out: string[] = [];
  for (const [k, v] of c) for (let i = 0; i < v; i++) out.push(k);
  return out.sort(cmpStr).join("");
}

export class TextComparison {
  readonly beforeChars: number;
  readonly afterChars: number;
  readonly beforeParagraphs: number;
  readonly afterParagraphs: number;
  readonly missing: Map<string, number>; // 修正前にあって修正後にない文字
  readonly extra: Map<string, number>; // 修正後に増えた文字

  constructor(
    beforeChars: number, afterChars: number, beforeParagraphs: number, afterParagraphs: number,
    missing: Map<string, number>, extra: Map<string, number>,
  ) {
    this.beforeChars = beforeChars;
    this.afterChars = afterChars;
    this.beforeParagraphs = beforeParagraphs;
    this.afterParagraphs = afterParagraphs;
    this.missing = missing;
    this.extra = extra;
  }

  get ok(): boolean {
    return this.missing.size === 0;
  }

  get missingCount(): number {
    return total(this.missing);
  }

  get extraCount(): number {
    return total(this.extra);
  }

  summary(redact = false): string[] {
    const lines = [
      `文字数（空白を除く）：${this.beforeChars} → ${this.afterChars}`,
      `文字のある段落の数：${this.beforeParagraphs} → ${this.afterParagraphs}`,
    ];
    if (this.ok) lines.push("失われた文字：なし");
    else {
      const detail = redact ? "" : "（" + Array.from(elements(this.missing)).slice(0, 40).join("") + "）";
      lines.push(`失われた文字：${this.missingCount} 文字${detail}`);
    }
    if (this.extra.size) {
      const detail = redact ? "" : "（" + Array.from(elements(this.extra)).slice(0, 40).join("") + "）";
      lines.push(`増えた文字：${this.extraCount} 文字${detail}`);
    }
    return lines;
  }

  toDict(redact = false) {
    const d: Record<string, unknown> = {
      ok: this.ok,
      before_chars: this.beforeChars,
      after_chars: this.afterChars,
      before_paragraphs: this.beforeParagraphs,
      after_paragraphs: this.afterParagraphs,
      missing_count: this.missingCount,
      extra_count: this.extraCount,
    };
    if (!redact) {
      d.missing = elements(this.missing);
      d.extra = elements(this.extra);
    }
    return d;
  }
}

export function compareParagraphs(before: string[], after: string[], allowedExtra = ""): TextComparison {
  const b = counter(before);
  const a = counter(after);
  const extra = subtract(a, b);
  for (const ch of allowedExtra) extra.delete(ch);
  return new TextComparison(
    total(b), total(a),
    before.filter((t) => strip(t)).length,
    after.filter((t) => strip(t)).length,
    subtract(b, a), extra,
  );
}
