// 自動修正：問題箇所を直したコピーを作る（元のファイルは変更しない）。Python 版 fixer/__init__.py の fix_file と同じ
//
// ファイルはブラウザの中で直し、できたファイルは利用者のパソコンに保存させるだけで、どこにも送らない。

import { needsCircledSeries, replaceChars } from "../charset.ts";
import { checkFile } from "../checks/index.ts";
import { MAX_FILE_NAME } from "../checks/rules.ts";
import { splitName } from "../checks/file.ts";
import { DocxPackage, W_T } from "../docx.ts";
import type { Report } from "../model.ts";
import { isEawFWA } from "../py.ts";
import { Fixer, type FitTextChange } from "./engine.ts";
import { FIT_TEXT_MANUAL, FIX_KEYS, fixOptions, type FitTextMode, type FixOptions, optionsFor } from "./options.ts";
import { compareParagraphs, documentText, TextComparison } from "./textCompare.ts";

export interface FixResult {
  outputName: string;
  output: Uint8Array;
  actions: string[]; // 実施した修正の説明
  actionsRedacted: string[]; // 文書由来の文字を含まない版
  before: Report;
  after: Report;
  textCheck: TextComparison; // 本文の文字が意図せず失われていないか
  options: FixOptions; // 実際に行った修正（見つかった問題に対応するものだけ）
  fitTextMode: FitTextMode | null; // 文字の均等割り付けの直し方
  fitTextChanges: FitTextChange[]; // 必ず確認してもらう
}

function halfWidth(s: string): number {
  let n = 0;
  for (const c of s) n += isEawFWA(c) ? 2 : 1;
  return n;
}

/** 「元の名前_修正.docx」。ファイル名の上限に収まるよう短縮する（Python 版 default_output_path と同じ） */
export function defaultOutputName(fileName: string): string {
  const [stem, suffix] = splitName(fileName);
  const tail = "_修正";
  let base = Array.from(stem);
  while (base.length && halfWidth(base.join("") + tail) > MAX_FILE_NAME) base = base.slice(0, -1);
  return base.join("") + tail + suffix;
}

/** fitTextMode：文字の均等割り付けの直し方。null・manual のときは直さない */
export async function fixFile(
  fileName: string, bytes: Uint8Array, requested: FixOptions = fixOptions(), fitTextMode: FitTextMode | null = null,
): Promise<FixResult> {
  const before = await checkFile(fileName, bytes);
  // 実際に見つかった問題に対応する修正だけを行う。見つかっていない項目の修正を初期値のまま実行すると、
  // スタイル定義などに利用者から見えない変更が入り、レイアウトが変わることがあるため
  const relevant = new Set(optionsFor(before));
  const options = Object.fromEntries(FIX_KEYS.map((k) => [k, requested[k] && relevant.has(k)])) as FixOptions;
  const beforeIds = new Set(before.findings.map((f) => f.id));
  if (!beforeIds.has("DISTRIBUTE")) fitTextMode = null;

  const pkg = await DocxPackage.open(bytes);
  if (pkg.isStrict) {
    throw new Error("Strict Open XML 形式の文書は自動修正できません。" +
      "Word で「Word 文書 (*.docx)」として別名保存してから、もう一度チェックしてください。");
  }
  // 修正後にあるべき本文：意図して取り除く部分（隠し文字・ルビ・変更履歴の削除分）を除き、
  // 環境依存文字の置き換えを段落ごとに再現したもの
  // 使用できない丸数字（㉒ 以上）があれば、①〜㉑ も (1) の形にそろえる（修正前の本文で決める）
  const circled = options.chars && needsCircledSeries(
    pkg.textParts().flatMap((part) => Array.from(part.root.iter(W_T), (t) => t.text ?? "")),
  );
  const expected = documentText(pkg, {
    skipHidden: options.hidden_text, skipRuby: options.east_asian_layout, skipMoved: options.revisions,
    transform: options.chars || options.symbols || options.variants
      ? (t) => replaceChars(t, options.symbols, options.variants, circled)[0] : null,
  });
  const actions: string[] = [];
  const actionsRedacted: string[] = [];
  const fixer = new Fixer(pkg, actions, actionsRedacted);
  fixer.circledSeries = circled;
  fixer.run(options, fitTextMode);
  const output = await pkg.save();
  const outputName = defaultOutputName(fileName);

  const textCheck = compareParagraphs(
    expected, documentText(await DocxPackage.open(output)), options.special_hyphens ? "-" : "",
  );
  if (!textCheck.ok) {
    const warning = `⚠ 本文の文字が、意図した修正のほかに ${textCheck.missingCount} 文字減っています。` +
      "修正版の内容を必ず確認してください。";
    actions.unshift(warning);
    actionsRedacted.unshift(warning);
  }

  const after = await checkFile(outputName, output);
  if (beforeIds.has("DISTRIBUTE") && (fitTextMode === null || fitTextMode === FIT_TEXT_MANUAL)) {
    const note = "※ 文字の均等割り付けは自動では直していません。Word で手作業で直してください。";
    actions.push(note);
    actionsRedacted.push(note);
  }
  return {
    outputName, output, actions, actionsRedacted, before, after, textCheck, options, fitTextMode,
    fitTextChanges: fixer.fitTextChanges,
  };
}
