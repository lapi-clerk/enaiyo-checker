// ブラウザ版を 1 つの HTML ファイル（dist/index.html）にまとめる。
// 画面・判定のプログラム・見た目の指定をすべて 1 つのファイルに埋め込むので、
// このファイルだけをダブルクリックしても、Web に置いても動く（外部のファイルを読み込まない）。
//
// 使い方（web/ で）: npm run build

import { build } from "esbuild";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const WEB = join(dirname(fileURLToPath(import.meta.url)), "..");
// 共通の見た目。開発の場所では LegalL/office-design/office.css を直接読む（コピーしない）。
// 公開リポジトリには office-design がないので、写すときに vendor/office.css として同梱したものを読む
const OFFICE_CSS = [join(WEB, "..", "..", "office-design", "office.css"), join(WEB, "vendor", "office.css")]
  .find((p) => existsSync(p));
if (!OFFICE_CSS) throw new Error("office.css が見つかりません");

const versionSrc = readFileSync(join(WEB, "src", "version.ts"), "utf-8");
const pick = (name) => new RegExp(`${name} = "([^"]+)"`).exec(versionSrc)[1];
const rulesSrc = readFileSync(join(WEB, "src", "checks", "rules.ts"), "utf-8");
const templateUrl = /TEMPLATE_URL = "([^"]+)"/.exec(rulesSrc)[1];

const result = await build({
  entryPoints: [join(WEB, "src", "ui", "main.ts")],
  bundle: true,
  format: "iife",
  target: ["chrome111", "edge111", "firefox113", "safari16.4"],
  minify: false, // 中身を誰でも読めるように、縮めない
  legalComments: "none",
  charset: "utf8",
  write: false,
});
let js = result.outputFiles[0].text;
// 埋め込んだプログラムの中に「</script」があると、そこでスクリプトが終わったと解釈されるため避ける
js = js.replace(/<\/(script)/gi, "<\\/$1");

const css = (path) => {
  const text = readFileSync(path, "utf-8");
  if (/<\/style/i.test(text)) throw new Error(`${path} に </style が含まれています`);
  return text;
};

const values = {
  TITLE: pick("APP_TITLE"),
  WEB_VERSION: pick("WEB_VERSION"),
  ENGINE_VERSION: pick("ENGINE_VERSION"),
  TEMPLATE_URL: templateUrl,
  OFFICE_CSS: css(OFFICE_CSS),
  APP_CSS: css(join(WEB, "src", "ui", "style.css")),
  APP_JS: js,
};
const html = readFileSync(join(WEB, "src", "ui", "index.html"), "utf-8").replace(/\{\{(\w+)\}\}/g, (all, key) => {
  if (!(key in values)) throw new Error(`index.html の ${all} に入れる値がありません`);
  return values[key];
});

mkdirSync(join(WEB, "dist"), { recursive: true });
const out = join(WEB, "dist", "index.html");
writeFileSync(out, html, "utf-8");
console.log(`dist/index.html を作りました（${(Buffer.byteLength(html) / 1024).toFixed(0)} KB）`);
