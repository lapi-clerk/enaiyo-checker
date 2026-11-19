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
    out.push({ name, data });
  }
  return out;
}
