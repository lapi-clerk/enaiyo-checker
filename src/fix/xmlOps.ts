// 自動修正で使う XML 操作の部品（Python 版 fixer/xml_ops.py と同じ）

import { NS } from "../docx.ts";
import { isEawFWA } from "../py.ts";
import { Element, XML_NS } from "../xml.ts";

export const XML_SPACE = `{${XML_NS}}space`;

/** 要素を取り除き、子要素（children を渡したときはそれ）をその位置に残す */
export function unwrap(el: Element, children?: Element[]): void {
  const parent = el.parent;
  if (parent === null) return;
  let idx = parent.index(el);
  for (const child of (children ?? el.children).slice()) {
    parent.insert(idx, child);
    idx += 1;
  }
  // 要素の後ろの tail テキスト（通常は空白）は無視してよい
  parent.remove(el);
}

export function remove(el: Element): void {
  if (el.parent !== null) el.parent.remove(el);
}

/** 全角は1字、半角は0.5字として数える */
export function charUnits(text: string): number {
  let n = 0;
  for (const c of text) n += isEawFWA(c) ? 1 : 0.5;
  return n;
}

/** Python の round()（0.5 ちょうどは偶数の側へ） */
export function pyRound(x: number): number {
  const f = Math.floor(x);
  const d = x - f;
  if (d < 0.5) return f;
  if (d > 0.5) return f + 1;
  return f % 2 === 0 ? f : f + 1;
}

/** text を widthChars 字分の幅にそろえるよう、文字の間に全角スペースを均等に入れる */
export function spreadWithSpaces(text: string, widthChars: number): string {
  const spaces = pyRound(widthChars - charUnits(text));
  if (spaces <= 0) return text;
  const cs = Array.from(text);
  if (cs.length === 1) return text + "　".repeat(spaces);
  const gaps = cs.length - 1;
  const base = Math.floor(spaces / gaps);
  const extra = spaces % gaps;
  let out = "";
  cs.forEach((ch, i) => {
    out += ch;
    if (i < gaps) out += "　".repeat(base + (i < extra ? 1 : 0));
  });
  return out;
}

/** まとまりの最初の run に文字をまとめ、残りの run の文字を消す（書式は最初の run のものを使う） */
export function setGroupText(group: Element[], text: string): void {
  const first = group[0];
  const ts = first.findall("w:t", NS);
  if (ts.length) {
    ts[0].text = text;
    ts[0].set(XML_SPACE, "preserve");
    for (const t of ts.slice(1)) remove(t);
  }
  for (const r of group.slice(1)) for (const t of r.findall("w:t", NS)) remove(t);
}
