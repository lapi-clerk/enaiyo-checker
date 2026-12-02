// docx（zip）の中身を取り出す。ブラウザに元からある DecompressionStream で展開するので、
// 外部の部品は使わない。

export class BadZipFile extends Error {
  constructor(message: string) {
    super(message);
    this.name = "BadZipFile";
  }
}

export interface ZipEntry {
  name: string;
  data: Uint8Array;
  /** 更新日時（MS-DOS 形式の時刻・日付。書き戻すときに元のまま使う） */
  dosTime?: number;
  dosDate?: number;
}

function u16(b: Uint8Array, o: number): number {
  return b[o] | (b[o + 1] << 8);
}

function u32(b: Uint8Array, o: number): number {
  return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
}

async function inflateRaw(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as BlobPart]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

const CP437_HIGH =
  "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■ ";

function decodeName(bytes: Uint8Array, utf8: boolean): string {
  if (utf8) return new TextDecoder("utf-8").decode(bytes);
  // Python の zipfile と同じく、UTF-8 の印がない名前は CP437 として読む
  let s = "";
  for (const b of bytes) s += b < 0x80 ? String.fromCharCode(b) : CP437_HIGH[b - 0x80];
  return s;
}

/** zip のファイル一覧を読み、中身を展開して返す（同じ名前が複数あれば後のものが残る） */
export async function readZip(buf: Uint8Array): Promise<ZipEntry[]> {
  // 終端レコード（End of central directory）を後ろから探す
  let eocd = -1;
  for (let o = buf.length - 22; o >= Math.max(0, buf.length - 22 - 0xffff); o--) {
    if (u32(buf, o) === 0x06054b50) {
      eocd = o;
      break;
    }
  }
  if (eocd < 0) throw new BadZipFile("File is not a zip file");
  const count = u16(buf, eocd + 10);
  const cdSize = u32(buf, eocd + 12);
  let cdOffset = u32(buf, eocd + 16);
  if (cdOffset === 0xffffffff || count === 0xffff) throw new BadZipFile("ZIP64 形式には対応していません");
  // 先頭に余分なデータがある zip（自己解凍形式など）にも対応する（Python の zipfile と同じ）
  const concat = eocd - cdSize - cdOffset;
  if (concat > 0) cdOffset += concat;

  const out: ZipEntry[] = [];
  let p = cdOffset;
  for (let k = 0; k < count; k++) {
    if (u32(buf, p) !== 0x02014b50) throw new BadZipFile("Bad magic number for central directory");
    const flags = u16(buf, p + 8);
    const method = u16(buf, p + 10);
    const dosTime = u16(buf, p + 12);
    const dosDate = u16(buf, p + 14);
    const compSize = u32(buf, p + 20);
    const nameLen = u16(buf, p + 28);
    const extraLen = u16(buf, p + 30);
    const commentLen = u16(buf, p + 32);
    const localOffset = u32(buf, p + 42) + (concat > 0 ? concat : 0);
    const name = decodeName(buf.subarray(p + 46, p + 46 + nameLen), (flags & 0x800) !== 0);
    p += 46 + nameLen + extraLen + commentLen;

    // ここから先（中身の読み出し）の失敗は、Python 版では zip の一覧を読んだ後に起きる。
    // 「zip ではない」とは区別するため、BadZipFile ではなく通常の例外にする
    if (u32(buf, localOffset) !== 0x04034b50) throw new Error("Bad magic number for file header");
    const lNameLen = u16(buf, localOffset + 26);
    const lExtraLen = u16(buf, localOffset + 28);
    const start = localOffset + 30 + lNameLen + lExtraLen;
    // フォルダの項目（"word/" など）も、Python 版と同じく中身が空のファイルとして残す
    if (flags & 0x1) throw new Error(`File ${name} is encrypted, password required for extraction`);
    const raw = buf.subarray(start, start + compSize);
    let data: Uint8Array;
    if (method === 0) data = raw.slice();
    else if (method === 8) {
      try {
        data = await inflateRaw(raw);
      } catch {
        throw new Error(`Error -3 while decompressing data (${name})`);
      }
    } else throw new Error(`That compression method is not supported (${method})`);
    out.push({ name, data, dosTime, dosDate });
  }
  return out;
}

// ---- zip を作る（自動修正の保存用） -------------------------------------------

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32(data: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

async function deflateRaw(data: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([data as BlobPart]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/**
 * zip を作る（すべて deflate で圧縮。Python 版の zipfile.ZIP_DEFLATED と同じ）。
 * 更新日時は項目の dosTime・dosDate を使い、なければ 1980-01-01 00:00（Python 版と同じ）。
 */
export async function writeZip(entries: ZipEntry[]): Promise<Uint8Array> {
  const enc = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const e of entries) {
    const name = enc.encode(e.name);
    const utf8 = /[^\x00-\x7f]/.test(e.name);
    const comp = await deflateRaw(e.data);
    const crc = crc32(e.data);
    const time = e.dosTime ?? 0;
    const date = e.dosDate ?? (0 << 9) | (1 << 5) | 1;
    const flags = utf8 ? 0x800 : 0;
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true); // 展開に必要な版（2.0）
    local.setUint16(6, flags, true);
    local.setUint16(8, 8, true); // deflate
    local.setUint16(10, time, true);
    local.setUint16(12, date, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, comp.length, true);
    local.setUint32(22, e.data.length, true);
    local.setUint16(26, name.length, true);
    local.setUint16(28, 0, true);
    chunks.push(new Uint8Array(local.buffer), name, comp);

    const cd = new DataView(new ArrayBuffer(46));
    cd.setUint32(0, 0x02014b50, true);
    cd.setUint16(4, 20, true);
    cd.setUint16(6, 20, true);
    cd.setUint16(8, flags, true);
    cd.setUint16(10, 8, true);
    cd.setUint16(12, time, true);
    cd.setUint16(14, date, true);
    cd.setUint32(16, crc, true);
    cd.setUint32(20, comp.length, true);
    cd.setUint32(24, e.data.length, true);
    cd.setUint16(28, name.length, true);
    cd.setUint32(42, offset, true);
    central.push(new Uint8Array(cd.buffer), name);
    offset += 30 + name.length + comp.length;
  }
  const cdSize = central.reduce((n, c) => n + c.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, entries.length, true);
  end.setUint16(10, entries.length, true);
  end.setUint32(12, cdSize, true);
  end.setUint32(16, offset, true);
  const all = [...chunks, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((n, c) => n + c.length, 0));
  let p = 0;
  for (const c of all) {
    out.set(c, p);
    p += c.length;
  }
  return out;
}
