// ファイル・形式・作成環境の検査（Python 版 checks/file.py）

import { isAllowedChar } from "../charset.ts";
import { DocxPackage, iterTag, NS, q, W_VAL } from "../docx.ts";
import { Finding, Location, Report } from "../model.ts";
import { chars, fmtFixed, fmtThousands, isDigitStr, isEawFWA, pyInt, sortedStr, strip } from "../py.ts";
import { CheckContext } from "./context.ts";
import { MAX_FILE_BYTES, MAX_FILE_NAME, NEAR_FILE_BYTES, TEMPLATE_URL } from "./rules.ts";

// 公式雛形のリボン設定（customUI/customUI14.xml）に入っている記号。雛形から作った文書かどうかの目印
const TEMPLATE_MARK = "NMLA";

function includesAscii(data: Uint8Array, s: string): boolean {
  outer: for (let i = 0; i + s.length <= data.length; i++) {
    for (let j = 0; j < s.length; j++) if (data[i + j] !== s.charCodeAt(j)) continue outer;
    return true;
  }
  return false;
}

/**
 * 公式雛形から作った文書か（雛形の印があるか）。Python 版 check_template_mark と同じ。
 * 公式雛形には中身が空のリボン設定 customUI/customUI14.xml があり、「NMLA4150525SVerA.0.1」という記号が入っている。
 */
export function hasTemplateMark(pkg: DocxPackage): boolean {
  return pkg.names().some(
    (name) => name.toLowerCase().startsWith("customui/") && includesAscii(pkg.data(name) ?? new Uint8Array(), TEMPLATE_MARK),
  );
}

export function check_template_mark(report: Report, ctx: CheckContext): void {
  if (hasTemplateMark(ctx.pkg)) return;
  const f = report.add(new Finding(
    "TEMPLATE_MARK", "error", "公式の雛形から作った文書ではないようです",
    '日本郵便の操作説明書には「規定の余白を設定済みの Microsoft Word 文書ファイル雛形を使用しないで作成された文書は差出しできません」とあります。公式の雛形には、雛形であることを示す印（リボンの設定 customUI と「NMLA4150525SVerA.0.1」という記号）が入っていますが、この文書には見つかりません。余白や文字の設定が雛形と同じでも、この印がないと文書確認で弾かれます（実際の差出しで、弾かれた文書にこの印だけを足したら通りました）。',
    ["「修正版を作成」で雛形の印を足す（本文・書式は変えません）",
      '公式の雛形を開き、本文を「テキストのみ保持」（Ctrl+Shift+V）で貼り付けて、体裁を整え直す', `雛形：${TEMPLATE_URL}`],
  ));
  f.auto_fixable = true;
}

function halfWidthLen(s: string): number {
  let n = 0;
  for (const c of s) n += isEawFWA(c) ? 2 : 1;
  return n;
}

/** Path(name).suffix と Path(name).stem */
export function splitName(name: string): [stem: string, suffix: string] {
  const i = name.lastIndexOf(".");
  if (0 < i && i < name.length - 1) return [name.slice(0, i), name.slice(i)];
  return [name, ""];
}

/**
 * ファイル名・形式の検査。
 * Python 版にある「保存場所のパスの長さ」は、ブラウザではファイルの保存場所が分からないため検査しない。
 */
export function check_file_basics(report: Report, fileName: string): void {
  const [stem, suffix] = splitName(fileName);
  if (suffix.toLowerCase() !== ".docx") {
    report.add(new Finding(
      "FILE_EXTENSION", "error", `ファイル形式が ${suffix || "(拡張子なし)"} です`,
      "送信できるのは Word の .docx 形式だけです（.doc や .pdf は不可）。",
      ["Wordで開き、「名前を付けて保存」で「Word 文書 (*.docx)」を選んで保存する"],
    ));
  }
  const n = halfWidthLen(stem);
  if (n > MAX_FILE_NAME) {
    report.add(new Finding(
      "FILE_NAME_LENGTH", "error", "ファイル名が長すぎます",
      `現在 ${n} 文字（半角換算）。拡張子を除いて半角${MAX_FILE_NAME}文字（全角${Math.floor(MAX_FILE_NAME / 2)}文字）以内にしてください。`,
      ["ファイル名を短く変更する"],
    ));
  } else {
    report.add(new Finding("FILE_NAME_LENGTH_OK", "info", `ファイル名の長さ：${n}文字（半角換算・上限${MAX_FILE_NAME}）`));
  }
  const bad = sortedStr(new Set(chars(stem).filter((c) => !isAllowedChar(c))));
  if (bad.length) {
    report.add(new Finding(
      "FILE_NAME_CHARS", "warning", "ファイル名に環境依存文字が含まれています",
      "使用している文字：" + bad.join(" "),
      ["ファイル名を一般的な文字（ひらがな・漢字・英数字）だけに変更する"],
      { sensitive: true },
    ));
  }
}

export function check_file_size(report: Report, ctx: CheckContext): void {
  const size = ctx.pkg.size;
  const mb = size / 1024 / 1024;
  if (size > MAX_FILE_BYTES) {
    report.add(new Finding(
      "FILE_SIZE", "error", `ファイルサイズが 3MB を超えています（${fmtFixed(mb, 2)}MB）`,
      "3MB を超えると「アップロードされたファイルに問題が発生したため、処理を中止しました。」" +
        "というエラーになります（日本郵便のよくある質問）。",
      ["画像や埋め込みフォントがあれば削除する（「ファイル」→「オプション」→「保存」→「ファイルにフォントを埋め込む」をオフ）",
        "雛形ファイルに本文を「テキストのみ保持」で貼り付けて作り直す"],
    ));
  } else if (size > NEAR_FILE_BYTES) {
    report.add(new Finding(
      "FILE_SIZE_NEAR", "warning", `ファイルサイズが 3MB の境界付近です（${fmtThousands(size)} バイト）`,
      "公式資料の「3MB」が 3,000,000 バイトか 3,145,728 バイトかを確認できないため、この範囲は警告にしています。",
      ["画像や埋め込みフォントを削除して、ファイルを小さくする"],
    ));
  }
}

export function check_strict(report: Report, ctx: CheckContext): void {
  if (ctx.pkg.isStrict) {
    report.add(new Finding(
      "STRICT_FORMAT", "warning", "「Strict Open XML 文書」形式で保存されています",
      "通常の Word 文書（.docx）とは内部の形式が違うため、このツールは読み替えて検査していますが、" +
        "すべての項目を正しく検査できたとは限りません。自動修正もできません。",
      ["デスクトップ版 Word で開き、「名前を付けて保存」→ ファイルの種類「Word 文書 (*.docx)」で別名保存する",
        "保存したファイルをもう一度チェックする"],
      { incomplete: true },
    ));
  }
}

export function check_alt_chunks(report: Report, ctx: CheckContext): void {
  const locs: Location[] = [];
  for (const part of ctx.parts) {
    for (const el of iterTag(part.root, "w:altChunk")) {
      const rid = el.get(q("r:id"));
      const hit = ctx.pkg.rels(part.name).find(([i]) => i === rid);
      const target = hit ? hit[2] : "";
      const kind = target.includes(".") ? target.slice(target.lastIndexOf(".") + 1).toUpperCase() : "不明な形式";
      locs.push(ctx.location(part, el, "", `埋め込まれた ${kind}`));
    }
  }
  if (locs.length) {
    const f = report.add(new Finding(
      "ALT_CHUNK", "warning", `別の形式の文章が埋め込まれています（${locs.length} 箇所）`,
      "HTML や RTF などの文章が、Word の通常の文章に変換されないまま入っています。" +
        "このツールはその中身を検査できません。",
      ["デスクトップ版 Word で開き、「名前を付けて保存」で別名保存する",
        "保存したファイルをもう一度チェックする（埋め込みが残っている場合は、本文を雛形に「テキストのみ保持」で貼り付け直す）"],
      { incomplete: true },
    ));
    f.locations = locs;
  }
}

export function check_protection(report: Report, ctx: CheckContext): void {
  const settings = ctx.pkg.settings();
  if (settings === null) return;
  const dp = settings.find("w:documentProtection", NS);
  const enforcement = dp !== null ? dp.get(q("w:enforcement")) : undefined;
  if (dp !== null && (enforcement === "1" || enforcement === "true" || enforcement === "on")) {
    report.add(new Finding(
      "EDIT_RESTRICTION", "warning", "編集の制限がかかっています",
      "e内容証明側で文書を処理できない可能性があります。",
      ["「校閲」→「編集の制限」→「保護の中止」で制限を解除して保存する"],
    ));
  }
  if (settings.find("w:writeProtection", NS) !== null) {
    report.add(new Finding(
      "WRITE_PROTECTION", "warning", "書き込みパスワード（読み取り専用の推奨）が設定されています",
      "", ["「名前を付けて保存」→「ツール」→「全般オプション」で書き込みパスワードを外して保存する"],
    ));
  }
  const custom = ctx.pkg.customProperties();
  if (custom !== null) {
    const names = custom.findall("cp:property", NS).map((p) => p.get("name", ""));
    if (names.includes("_MarkAsFinal")) {
      report.add(new Finding("MARK_AS_FINAL", "info", "「最終版にする」が設定されています",
        "編集する場合は、画面上部の「編集する」を押してください。"));
    }
    if (names.some((n) => n.startsWith("MSIP_Label_"))) {
      report.add(new Finding("SENSITIVITY_LABEL", "info", "秘密度ラベルが設定されています（暗号化なし）",
        "ラベルによって透かしやヘッダーが自動で入る場合は、別の項目で検出されます。"));
    }
  }
}

const EXTERNAL_KINDS: Record<string, string> = {
  image: "外部の画像", oleObject: "外部のオブジェクト", subDocument: "サブ文書", package: "外部のファイル",
};

export function check_macros_and_links(report: Report, ctx: CheckContext): void {
  const names = ctx.pkg.names();
  if (names.some((n) => n.toLowerCase().endsWith("vbaproject.bin"))) {
    report.add(new Finding(
      "MACRO", "warning", "マクロが含まれています",
      "拡張子が .docx でもマクロが入っていることがあります。",
      ["雛形ファイルに本文を「テキストのみ保持」で貼り付けて作り直す"],
    ));
  }
  if (names.some((n) => n.toLowerCase().startsWith("word/activex/"))) {
    report.add(new Finding(
      "ACTIVEX", "warning", "ActiveX コントロール（フォーム部品）が含まれています",
      "文字以外の部品として扱われる可能性があります。",
      ["「開発」タブでコントロールを削除する、または雛形に本文を「テキストのみ保持」で貼り付ける"],
    ));
  }
  const external: Location[] = [];
  for (const part of ctx.parts) {
    for (const [, kind, , mode] of ctx.pkg.rels(part.name)) {
      if (mode === "External" && Object.hasOwn(EXTERNAL_KINDS, kind)) external.push(new Location(part.area, "", EXTERNAL_KINDS[kind]));
    }
  }
  if (external.length) {
    const f = report.add(new Finding(
      "EXTERNAL_LINK", "warning", `外部のファイルへのリンクが ${external.length} 個あります`,
      "文書の外にある画像やファイルを参照しています。",
      ["リンクしている画像・オブジェクトを削除する"],
    ));
    f.locations = external;
  }
}

const COMPAT_VERSIONS: Record<number, string> = { 11: "Word 2003", 12: "Word 2007", 14: "Word 2010", 15: "Word 2013 以降" };

export function check_environment(report: Report, ctx: CheckContext): void {
  const settings = ctx.pkg.settings();
  if (settings !== null) {
    const mode = settings.find("w:compat/w:compatSetting[@w:name='compatibilityMode']", NS);
    const v = mode !== null ? mode.get(W_VAL) : undefined;
    const version = mode !== null && isDigitStr(v || "") ? pyInt(v) : 11;
    if (version < 15) {
      report.add(new Finding(
        "COMPAT_MODE", "info", `互換モードの文書です（${COMPAT_VERSIONS[version] ?? "古い Word"} 形式）`,
        "e内容証明の対応ソフトは Word 2016 以降です。表示の違いが気になる場合は「ファイル」→「情報」→「変換」を実行してください。",
      ));
    }
  }
  const app = ctx.pkg.appProperties();
  const name = app !== null ? app.find("ep:Application", NS) : null;
  if (name !== null && name.text && !name.text.includes("Microsoft")) {
    report.add(new Finding(
      "APP_NOT_WORD", "info", `Word 以外のソフトで保存された文書の可能性があります（${strip(name.text)}）`,
      "e内容証明の対応ソフトは Word 2016 以降です。Word で開いて保存し直すと安全です。",
    ));
  }
}
