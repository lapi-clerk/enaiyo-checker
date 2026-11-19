// ブラウザ版はチェックだけを行い、自動修正（Windows 版の「修正版を作成」）はない。
// 判定の文面は Python 版と同じものを使い（試験で一致を確かめるため）、画面に出す直前に
// 「修正版を作成」を前提にした案内だけをここで差し替える。

import type { Finding } from "../model.ts";

const STEP_REPLACE: [string, string][] = [
  // 均等割り付け：「どの方法でも」は修正版の直し方（3通り）を受けた言い方
  ["どの方法でも、直した後に", "直した後に"],
  ["心配な場合は「修正版を作成」で", "心配な場合は Word の「置換」（Ctrl+H）で"],
  [
    "［自動］の文字は「修正版を作成」で置き換えられる（例：半角カナ → 全角カナ）",
    "［置き換え］の文字は、Word の「置換」（Ctrl+H）で示した文字に置き換える（半角カナは、選んで「ホーム」→「文字種の変換」→「全角」）",
  ],
];

/** 画面・コピーに出す「直し方」 */
export function stepsFor(f: Finding): string[] {
  const out: string[] = [];
  for (let step of f.fix_steps) {
    for (const [from, to] of STEP_REPLACE) step = step.replace(from, to);
    if (step.startsWith("「修正版を作成」で")) continue; // 自動修正の案内（ブラウザ版にはない）
    step = step.replace(/^Word で直す場合[：は]/, "");
    out.push(step);
  }
  return out;
}

/** 画面・コピーに出す説明文 */
export function messageFor(f: Finding): string {
  return f.message.replaceAll("［自動］", "［置き換え］");
}
