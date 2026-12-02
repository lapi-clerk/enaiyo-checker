// 小さな XML の読み取り器。Python 版が使う lxml の要素と同じ使い方ができるようにしてある
// （tag は "{名前空間}名前"、get・find・findall・iter・iterancestors）。
//
// ブラウザの DOMParser を使わないのは、ブラウザと試験（Node）で同じ動きにするため。
// docx の XML に出てくるもの（要素・属性・名前空間・文字参照・CDATA・コメント・処理命令）を扱う。
//
// 自動修正のために、読んだ XML を書き戻せる（serializeXml）。書き戻しは Python 版が使う lxml と
// 1 バイト単位で同じになるようにしてある（接頭辞・名前空間の宣言・属性の並び・要素の後ろの文字・
// コメントを元のまま残し、文字の書き方〔&gt; や &#10; など〕も lxml に合わせる）。
// コメントと処理命令は、lxml と同じく子として持つ（tag が COMMENT・PI のもの）。

export const XML_NS = "http://www.w3.org/XML/1998/namespace";
export const COMMENT = "#comment";
export const PI = "#pi";

export class XmlError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "XMLSyntaxError";
  }
}

export class Element {
  tag: string; // "{ns}local" または "local"
  ns: string;
  localName: string;
  attrib: Map<string, string> = new Map();
  children: Element[] = [];
  parent: Element | null = null;
  text: string | null = null;
  /** 要素の後ろ（次の兄弟の前）にある文字。lxml と同じく要素と一緒に動く */
  tail: string | null = null;
  /** 読んだときの接頭辞（"" は既定の名前空間）。作った要素は null（書き出すときに決める） */
  prefix: string | null = null;
  /** この要素で宣言している名前空間 [接頭辞, URI]（元の並び） */
  nsDecls: [string, string][] = [];
  /** 属性ごとの読んだときの接頭辞 */
  attrPrefix: Map<string, string> = new Map();
  /** コメント・処理命令の中身（元のまま） */
  raw = "";

  constructor(ns: string, localName: string) {
    this.ns = ns;
    this.localName = localName;
    this.tag = ns ? `{${ns}}${localName}` : localName;
  }

  /** lxml の el.set(name, value)（ある属性は位置を変えずに値だけ変える） */
  set(name: string, value: string): void {
    this.attrib.set(name, value);
  }

  /** 子の位置（lxml の parent.index(child)） */
  index(child: Element): number {
    const i = this.children.indexOf(child);
    if (i < 0) throw new Error("子要素ではありません");
    return i;
  }

  /** lxml の parent.remove(child)：後ろの文字（tail）ごと取り除く */
  remove(child: Element): void {
    this.children.splice(this.index(child), 1);
    child.parent = null;
  }

  /** lxml の parent.insert(i, child)：元の親からは外して入れる */
  insert(i: number, child: Element): void {
    adoptNamespaces(child, this);
    if (child.parent) child.parent.remove(child);
    this.children.splice(i, 0, child);
    child.parent = this;
  }

  append(child: Element): void {
    this.insert(this.children.length, child);
  }

  /** lxml の parent.replace(old, new) */
  replace(old: Element, el: Element): void {
    const i = this.index(old);
    this.remove(old);
    this.insert(i, el);
  }

  get(name: string): string | undefined;
  get(name: string, fallback: string): string;
  get(name: string, fallback?: string): string | undefined {
    const v = this.attrib.get(name);
    return v === undefined ? fallback : v;
  }

  get length(): number {
    return this.children.length;
  }

  /** 自分を含む子孫を文書の順に。tags を渡すとその名前だけ */
  *iter(...tags: string[]): Generator<Element> {
    const want = tags.length ? new Set(tags) : null;
    const stack: Element[] = [this];
    while (stack.length) {
      const el = stack.pop()!;
      if (!want || want.has(el.tag)) yield el;
      for (let i = el.children.length - 1; i >= 0; i--) stack.push(el.children[i]);
    }
  }

  /** 親から順に祖先をたどる。tag を渡すとその名前だけ */
  *iterancestors(tag?: string): Generator<Element> {
    let p = this.parent;
    while (p) {
      if (!tag || p.tag === tag) yield p;
      p = p.parent;
    }
  }

  find(path: string, ns: Record<string, string>): Element | null {
    for (const el of this.findall(path, ns)) return el;
    return null;
  }

  /**
   * ElementPath の一部（lxml の find/findall）。使う形だけを扱う：
   *   "w:rPr/w:sz"、".//a:minorFont"、"a:font[@script='Jpan']"、"w:compatSetting[@w:name='x']"
   */
  findall(path: string, ns: Record<string, string>): Element[] {
    let current: Element[] = [this];
    let descendant = false;
    const steps = path.split("/");
    for (let i = 0; i < steps.length; i++) {
      const step = steps[i];
      if (step === ".") {
        continue;
      }
      if (step === "") {
        descendant = true;
        continue;
      }
      const m = /^([^\[]+)(?:\[@([^=\]]+)=['"]([^'"]*)['"]\])?$/.exec(step);
      if (!m) throw new Error(`扱えない検索式です: ${path}`);
      const tag = qname(m[1], ns);
      const attrName = m[2] ? qname(m[2], ns, true) : null;
      const attrValue = m[3];
      const next: Element[] = [];
      const seen = new Set<Element>();
      for (const base of current) {
        const candidates = descendant ? Array.from(base.iter()).slice(1) : base.children;
        for (const el of candidates) {
          if (el.tag !== tag && (tag !== "*" || isMisc(el))) continue;
          if (attrName !== null && el.attrib.get(attrName) !== attrValue) continue;
          if (!seen.has(el)) {
            seen.add(el);
            next.push(el);
          }
        }
      }
      current = next;
      descendant = false;
    }
    return current;
  }
}

/** 名前空間 URI に対応する接頭辞を、自分から祖先へ向けて探す（見つからなければ null） */
function lookupPrefix(el: Element | null, uri: string, attr: boolean): string | null {
  for (let e = el; e; e = e.parent) {
    for (const [p, u] of e.nsDecls) if (u === uri && !(attr && p === "")) return p;
  }
  return null;
}

/** 接頭辞に対応する URI を、自分から祖先へ向けて探す */
function lookupUri(el: Element | null, prefix: string): string | null {
  for (let e = el; e; e = e.parent) {
    for (const [p, u] of e.nsDecls) if (p === prefix) return u;
  }
  return prefix === "" ? "" : null;
}

/**
 * 要素を別の場所へ動かす前に、使っている接頭辞のうち移動先で見えなくなるものの宣言を要素自身に写す
 * （lxml も移動した要素に宣言を付け直す）。
 */
function adoptNamespaces(el: Element, dest: Element): void {
  if (!el.parent) return;
  for (const e of el.iter()) {
    const uses: [string, string][] = [];
    if (e.prefix !== null && !isMisc(e)) uses.push([e.prefix, e.ns]);
    for (const [key, p] of e.attrPrefix) {
      const m = /^\{([^}]*)\}/.exec(key);
      if (m && p !== "xml") uses.push([p, m[1]]);
    }
    for (const [p, uri] of uses) {
      // 移動する部分の中で宣言されていれば、宣言ごと一緒に動く
      let inside = false;
      for (let a: Element | null = e; a && !inside; a = a === el ? null : a.parent) {
        if (a.nsDecls.some(([dp]) => dp === p)) inside = true;
      }
      if (inside || lookupUri(dest, p) === uri) continue;
      if (!el.nsDecls.some(([dp]) => dp === p)) el.nsDecls.push([p, uri]);
    }
  }
}

/** 新しい要素を作る（lxml の makeelement / SubElement） */
export function makeElement(tag: string, parent: Element | null = null): Element {
  const m = /^\{([^}]*)\}(.*)$/.exec(tag);
  const el = m ? new Element(m[1], m[2]) : new Element("", tag);
  if (parent) parent.append(el);
  return el;
}

export function isMisc(el: Element): boolean {
  return el.tag === COMMENT || el.tag === PI;
}

/** "w:p" → "{namespace}p"。属性名で接頭辞がないものは名前空間なし */
export function qname(name: string, ns: Record<string, string>, isAttr = false): string {
  if (name === "*") return name;
  const i = name.indexOf(":");
  if (i < 0) return isAttr ? name : name;
  const prefix = name.slice(0, i);
  const uri = prefix === "xml" ? XML_NS : ns[prefix];
  if (uri === undefined) throw new Error(`未知の接頭辞です: ${prefix}`);
  return `{${uri}}${name.slice(i + 1)}`;
}

// ---- 読み取り ----------------------------------------------------------------

const PREDEFINED: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

function decodeEntities(s: string, pos: number): string {
  if (s.indexOf("&") < 0) return s;
  return s.replace(/&([^;&\s]*);?/g, (all, name: string) => {
    if (!all.endsWith(";")) throw new XmlError(`実体参照が閉じていません（位置 ${pos}）`);
    if (name.startsWith("#x") || name.startsWith("#X")) {
      const n = Number.parseInt(name.slice(2), 16);
      if (!Number.isFinite(n) || !/^[0-9a-fA-F]+$/.test(name.slice(2))) throw new XmlError(`不正な文字参照 &${name};`);
      return String.fromCodePoint(n);
    }
    if (name.startsWith("#")) {
      if (!/^[0-9]+$/.test(name.slice(1))) throw new XmlError(`不正な文字参照 &${name};`);
      return String.fromCodePoint(Number.parseInt(name.slice(1), 10));
    }
    const v = PREDEFINED[name];
    if (v === undefined) throw new XmlError(`定義されていない実体参照 &${name};`);
    return v;
  });
}

const NAME = "[^\\s/>=\"'<]+";
const ATTR_RE = new RegExp(`(${NAME})\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "y");

interface RawElement {
  el: Element;
  prefix: string;
  rawAttrs: [string, string][];
  scope: Map<string, string>;
  textClosed: boolean;
}

/** XML の文字列を読み、ルート要素を返す */
export function parseXml(source: string): Element {
  // 改行の正規化（XML の規則：CR+LF・CR は LF として読む）
  const s = source.replace(/\r\n?/g, "\n");
  let i = 0;
  const n = s.length;
  const stack: RawElement[] = [];
  let root: Element | null = null;
  const baseScope = new Map<string, string>([["xml", XML_NS]]);

  const appendMisc = (tag: string, raw: string) => {
    const top = stack[stack.length - 1];
    if (!top) return; // ルート要素の外のコメント・処理命令は、lxml でも書き戻さない
    const el = new Element("", tag);
    el.raw = raw;
    el.parent = top.el;
    top.el.children.push(el);
    top.textClosed = true;
  };

  const appendText = (text: string) => {
    const top = stack[stack.length - 1];
    if (!top) {
      if (text.trim()) throw new XmlError("ルート要素の外に文字があります");
      return;
    }
    if (top.textClosed) {
      // 子要素（コメントなどを含む）より後ろの文字は、その子の tail（lxml と同じ）
      const last = top.el.children[top.el.children.length - 1];
      last.tail = (last.tail ?? "") + text;
      return;
    }
    top.el.text = (top.el.text ?? "") + text;
  };

  while (i < n) {
    const lt = s.indexOf("<", i);
    if (lt < 0) {
      appendText(decodeEntities(s.slice(i), i));
      break;
    }
    if (lt > i) appendText(decodeEntities(s.slice(i, lt), i));
    i = lt;
    if (s.startsWith("<!--", i)) {
      const end = s.indexOf("-->", i + 4);
      if (end < 0) throw new XmlError("コメントが閉じていません");
      appendMisc(COMMENT, s.slice(i, end + 3));
      i = end + 3;
    } else if (s.startsWith("<![CDATA[", i)) {
      const end = s.indexOf("]]>", i + 9);
      if (end < 0) throw new XmlError("CDATA が閉じていません");
      appendText(s.slice(i + 9, end));
      i = end + 3;
    } else if (s.startsWith("<?", i)) {
      const end = s.indexOf("?>", i + 2);
      if (end < 0) throw new XmlError("処理命令が閉じていません");
      appendMisc(PI, s.slice(i, end + 2));
      i = end + 2;
    } else if (s.startsWith("<!DOCTYPE", i)) {
      // 内部サブセット（[...]）を含めて読み飛ばす
      let j = i + 9;
      let depth = 0;
      for (; j < n; j++) {
        const c = s[j];
        if (c === "[") depth++;
        else if (c === "]") depth--;
        else if (c === ">" && depth <= 0) break;
      }
      i = j + 1;
    } else if (s[i + 1] === "/") {
      const end = s.indexOf(">", i);
      if (end < 0) throw new XmlError("終了タグが閉じていません");
      const name = s.slice(i + 2, end).trim();
      const top = stack.pop();
      if (!top) throw new XmlError(`対応する開始タグがありません: ${name}`);
      const expected = top.prefix ? `${top.prefix}:${top.el.localName}` : top.el.localName;
      if (name !== expected) throw new XmlError(`タグの対応が違います: ${expected} と ${name}`);
      if (stack.length === 0) root = top.el;
      i = end + 1;
    } else {
      // 開始タグ
      const nameMatch = new RegExp(NAME, "y");
      nameMatch.lastIndex = i + 1;
      const nm = nameMatch.exec(s);
      if (!nm) throw new XmlError(`タグ名を読めません（位置 ${i}）`);
      const qn = nm[0];
      let j = i + 1 + qn.length;
      const rawAttrs: [string, string][] = [];
      let selfClose = false;
      for (;;) {
        while (j < n && /\s/.test(s[j])) j++;
        if (s[j] === ">") {
          j++;
          break;
        }
        if (s[j] === "/" && s[j + 1] === ">") {
          selfClose = true;
          j += 2;
          break;
        }
        ATTR_RE.lastIndex = j;
        const am = ATTR_RE.exec(s);
        if (!am) throw new XmlError(`属性を読めません（${qn}、位置 ${j}）`);
        const raw = am[2] !== undefined ? am[2] : am[3];
        if (raw.includes("<")) throw new XmlError("属性の値に < があります");
        // 属性値の正規化（タブ・改行は空白として読む）。文字参照で書いたものはそのまま
        rawAttrs.push([am[1], decodeEntities(raw.replace(/[\t\n]/g, " "), j)]);
        j = ATTR_RE.lastIndex;
      }
      const parentScope = stack.length ? stack[stack.length - 1].scope : baseScope;
      let scope = parentScope;
      for (const [name, value] of rawAttrs) {
        if (name === "xmlns" || name.startsWith("xmlns:")) {
          if (scope === parentScope) scope = new Map(parentScope);
          scope.set(name === "xmlns" ? "" : name.slice(6), value);
        }
      }
      const ci = qn.indexOf(":");
      const prefix = ci >= 0 ? qn.slice(0, ci) : "";
      const local = ci >= 0 ? qn.slice(ci + 1) : qn;
      const uri = scope.get(prefix);
      if (prefix && uri === undefined) throw new XmlError(`名前空間の接頭辞 ${prefix} が宣言されていません`);
      const el = new Element(uri ?? "", local);
      el.prefix = prefix;
      for (const [name, value] of rawAttrs) {
        if (name === "xmlns" || name.startsWith("xmlns:")) {
          el.nsDecls.push([name === "xmlns" ? "" : name.slice(6), value]);
          continue;
        }
        const ai = name.indexOf(":");
        if (ai < 0) {
          el.attrib.set(name, value);
        } else {
          const ap = name.slice(0, ai);
          const auri = scope.get(ap);
          if (auri === undefined) throw new XmlError(`名前空間の接頭辞 ${ap} が宣言されていません`);
          const key = `{${auri}}${name.slice(ai + 1)}`;
          el.attrib.set(key, value);
          el.attrPrefix.set(key, ap);
        }
      }
      const parent = stack[stack.length - 1];
      if (parent) {
        el.parent = parent.el;
        parent.el.children.push(el);
        parent.textClosed = true;
      } else if (root) {
        throw new XmlError("ルート要素が 2 つあります");
      }
      if (selfClose) {
        if (!parent) root = el;
      } else {
        stack.push({ el, prefix, rawAttrs, scope, textClosed: false });
      }
      i = j;
    }
  }
  if (stack.length) throw new XmlError(`閉じていない要素があります: ${stack[stack.length - 1].el.localName}`);
  if (!root) throw new XmlError("XML の要素がありません");
  return root;
}

/** XML のバイト列を文字列にする（BOM と XML 宣言の encoding を見る） */
export function decodeXml(bytes: Uint8Array): string {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(3));
  }
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le", { fatal: true }).decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be", { fatal: true }).decode(bytes.subarray(2));
  if (bytes[0] === 0x3c && bytes[1] === 0x00) return new TextDecoder("utf-16le", { fatal: true }).decode(bytes);
  if (bytes[0] === 0x00 && bytes[1] === 0x3c) return new TextDecoder("utf-16be", { fatal: true }).decode(bytes);
  const head = new TextDecoder("latin1").decode(bytes.subarray(0, 200));
  const m = /^<\?xml[^>]*encoding\s*=\s*["']([A-Za-z0-9._-]+)["']/.exec(head);
  const label = m ? m[1].toLowerCase() : "utf-8";
  try {
    return new TextDecoder(label, { fatal: true }).decode(bytes);
  } catch (e) {
    throw new XmlError(`文字コード ${label} として読めません`);
  }
}

// ---- 書き出し（lxml の etree.tostring(root, encoding="UTF-8") と同じ形） ----------------

function escapeText(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\r/g, "&#13;");
}

function escapeAttr(s: string): string {
  return s
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    .replace(/\n/g, "&#10;").replace(/\r/g, "&#13;").replace(/\t/g, "&#9;");
}

/** 要素を XML の文字列にする（XML 宣言は付けない。要素自身の tail は書かない） */
export function serializeXml(root: Element): string {
  const out: string[] = [];
  let generated = 0;

  const write = (el: Element, isRoot: boolean) => {
    if (el.tag === COMMENT || el.tag === PI) {
      out.push(el.raw);
    } else {
      const decls = el.nsDecls.slice();
      const declared = (p: string) => decls.some(([dp]) => dp === p);
      // 要素の接頭辞：読んだときのものが今も通じればそれを使い、だめなら探す（なければ宣言を足す）
      let prefix: string | null = null;
      if (el.prefix !== null && (declared(el.prefix) ? decls.find(([dp]) => dp === el.prefix)![1] : lookupUri(el.parent, el.prefix)) === el.ns) {
        prefix = el.prefix;
      } else {
        const found = decls.find(([, u]) => u === el.ns)?.[0] ?? lookupPrefix(el.parent, el.ns, false);
        if (found !== null && found !== undefined) prefix = found;
        else if (!el.ns) prefix = "";
        else {
          prefix = `ns${generated++}`;
          decls.push([prefix, el.ns]);
        }
      }
      const attrs: string[] = [];
      for (const [key, value] of el.attrib) {
        const m = /^\{([^}]*)\}(.*)$/.exec(key);
        if (!m) {
          attrs.push(`${key}="${escapeAttr(value)}"`);
          continue;
        }
        const [, uri, local] = m;
        let ap: string | null = null;
        if (uri === XML_NS) ap = "xml";
        else {
          const orig = el.attrPrefix.get(key);
          const resolve = (p: string) => (declared(p) ? decls.find(([dp]) => dp === p)![1] : lookupUri(el.parent, p));
          if (orig !== undefined && resolve(orig) === uri) ap = orig;
          else {
            ap = decls.find(([p, u]) => u === uri && p !== "")?.[0] ?? lookupPrefix(el.parent, uri, true);
            if (ap === null || ap === undefined) {
              ap = `ns${generated++}`;
              decls.push([ap, uri]);
            }
          }
        }
        attrs.push(`${ap}:${local}="${escapeAttr(value)}"`);
      }
      const name = prefix ? `${prefix}:${el.localName}` : el.localName;
      let head = `<${name}`;
      for (const [p, u] of decls) head += ` ${p ? `xmlns:${p}` : "xmlns"}="${escapeAttr(u)}"`;
      for (const a of attrs) head += ` ${a}`;
      if (!el.children.length && el.text === null) {
        out.push(head + "/>");
      } else {
        out.push(head + ">");
        if (el.text !== null) out.push(escapeText(el.text));
        for (const c of el.children) write(c, false);
        out.push(`</${name}>`);
      }
    }
    if (!isRoot && el.tail !== null) out.push(escapeText(el.tail));
  };
  write(root, true);
  return out.join("");
}
