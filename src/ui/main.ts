// 画面の動き。ファイルはブラウザの中で読むだけで、どこにも送らない
// （ページの Content-Security-Policy で外部との通信そのものを禁止している）。
//
// 文書から来た文字（本文・ファイル名など）は textContent でだけ画面に出す（HTML として解釈させない）。

import { checkFile, TEMPLATE_URL } from "../checks/index.ts";
import { splitName } from "../checks/file.ts";
import { fixFile, type FixResult } from "../fix/index.ts";
import {
  FIT_TEXT_MODES, FIT_TEXT_SPACES, FIX_DEFAULTS, FIX_LABELS, FIX_NOTES, type FitTextMode, type FixKey, fixOptions,
  optionsFor,
} from "../fix/options.ts";
import type { Finding, Report, Verdict } from "../model.ts";
import { APP_TITLE, ENGINE_VERSION, WEB_VERSION } from "../version.ts";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const drop = $<HTMLLabelElement>("drop");
const input = $<HTMLInputElement>("file");
const dropTitle = $("drop-title");
const dropSub = $("drop-sub");
const empty = $("empty");
const result = $("result");
const findingsBox = $("findings");

let current: Report | null = null;
let currentBytes: Uint8Array | null = null; // 今表示している結果のファイルの中身（修正版を作るときに使う）

// ---- 小さな部品 -------------------------------------------------------------

function el<K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

const SVG_NS = "http://www.w3.org/2000/svg";

/** 判定の印（記号は文字で置かず図で描く：style-guide 第2節） */
function verdictIcon(verdict: Verdict): SVGSVGElement {
  const svg = document.createElementNS(SVG_NS, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  svg.setAttribute("stroke-width", "2.2");
  svg.setAttribute("stroke-linecap", "round");
  svg.setAttribute("stroke-linejoin", "round");
  const circle = document.createElementNS(SVG_NS, "circle");
  circle.setAttribute("cx", "12");
  circle.setAttribute("cy", "12");
  circle.setAttribute("r", "10");
  svg.append(circle);
  const paths: Record<Verdict, string> = {
    ng: "M8.5 8.5l7 7M15.5 8.5l-7 7",
    caution: "M12 7v6.5M12 17h.01",
    ok: "M7.5 12.5l3 3 6-6.5",
    incomplete: "M9.5 9.5a2.5 2.5 0 1 1 3.6 2.2c-.7.4-1.1.9-1.1 1.8M12 17h.01",
  };
  const path = document.createElementNS(SVG_NS, "path");
  path.setAttribute("d", paths[verdict]);
  svg.append(path);
  return svg;
}

let toastTimer = 0;
function toast(text: string): void {
  const t = $("toast");
  t.textContent = text;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => (t.hidden = true), 2200);
}

// ---- 結果の表示 -------------------------------------------------------------

function findingCard(f: Finding, kind: "error" | "incomplete" | "warning", open: boolean): HTMLDetailsElement {
  const d = el("details", "finding");
  d.open = open;
  const summary = el("summary");
  summary.append(el("span", `dot ${kind}`), el("span", "finding-title", f.title));
  if (f.incomplete) summary.append(el("span", "pill neutral", "検査未完了"));
  else if (f.auto_fixable) summary.append(el("span", "pill accent", f.partial_fix ? "一部自動修正可" : "自動修正可"));
  d.append(summary);

  const body = el("div", "finding-body");
  if (f.message) body.append(el("p", "finding-message", f.message));
  if (f.locations.length) {
    body.append(el("h4", undefined, "見つかった場所"));
    const ul = el("ul");
    for (const loc of f.locations.slice(0, 12)) ul.append(el("li", undefined, loc.format()));
    body.append(ul);
    if (f.locations.length > 12) body.append(el("div", "more", `ほか ${f.locations.length - 12} 箇所`));
  }
  const steps = f.fix_steps;
  if (steps.length) {
    body.append(el("h4", undefined, "直し方"));
    const ol = el("ol");
    for (const step of steps) {
      const li = el("li");
      if (step.startsWith("雛形：")) {
        li.append("雛形：");
        const a = el("a", undefined, "日本郵便の雛形ファイル（ダウンロードのページ）");
        a.href = TEMPLATE_URL;
        a.target = "_blank";
        a.rel = "noopener noreferrer";
        li.append(a);
      } else {
        li.textContent = step;
      }
      ol.append(li);
    }
    body.append(ol);
  }
  d.append(body);
  return d;
}

function showReport(report: Report): void {
  current = report;
  empty.hidden = true;
  result.hidden = false;
  drop.classList.add("is-loaded");
  dropTitle.textContent = report.fileName;
  dropSub.textContent = "別のファイルは、ドロップするかクリックして選んでください";

  const v = report.verdict;
  const banner = $("verdict");
  banner.className = `verdict ${v}`;
  $("verdict-icon").replaceChildren(verdictIcon(v));
  $("verdict-text").textContent = report.verdictText;
  let counts = `エラー ${report.errors.length} 件　・　警告 ${report.warnings.length} 件`;
  if (report.incompletes.length) counts += `　・　検査できなかった部分 ${report.incompletes.length} 件`;
  const fixable = fixableFindings(report);
  if (fixable.length) counts += `　・　うち ${fixable.length} 項目は自動修正できます`;
  $("verdict-counts").textContent = counts;
  $<HTMLButtonElement>("fix-open").disabled = !fixable.length;
  $<HTMLButtonElement>("fix-open").title = fixable.length ? "" : "自動で直せる項目はありません";

  findingsBox.replaceChildren();
  const groups: ["error" | "incomplete" | "warning", string, Finding[], boolean][] = [
    ["error", "エラー（修正が必要）", report.errors, true],
    ["incomplete", "検査できなかった部分（問題の有無が分かりません）", report.incompletes, true],
    ["warning", "警告（確認が必要）", report.warnings, false],
  ];
  for (const [kind, head, items, open] of groups) {
    if (!items.length) continue;
    findingsBox.append(el("div", `group-head ${kind}`, `${head}　${items.length} 件`));
    for (const f of items) findingsBox.append(findingCard(f, kind, open));
  }
  if (report.infos.length) {
    findingsBox.append(el("div", "group-head info", "参考情報"));
    const ul = el("ul", "infos");
    for (const f of report.infos) ul.append(el("li", undefined, f.title));
    findingsBox.append(ul);
  }
  banner.scrollIntoView({ block: "nearest" });
}

function showFailure(fileName: string, error: unknown): void {
  current = null;
  currentBytes = null;
  empty.hidden = true;
  result.hidden = false;
  drop.classList.add("is-loaded");
  dropTitle.textContent = fileName;
  dropSub.textContent = "別のファイルは、ドロップするかクリックして選んでください";
  $("verdict").className = "verdict incomplete";
  $("verdict-icon").replaceChildren(verdictIcon("incomplete"));
  $("verdict-text").textContent = "チェックできませんでした";
  $("verdict-counts").textContent =
    "ファイルを読み込む途中で問題が起きました。Word で開いて「名前を付けて保存」で .docx として保存し直し、もう一度お試しください。";
  findingsBox.replaceChildren(el("p", "note", `（詳しい内容：${error instanceof Error ? error.message : String(error)}）`));
}

// ---- ファイルの読み込み -------------------------------------------------------

async function load(file: File): Promise<void> {
  dropTitle.textContent = file.name;
  dropSub.textContent = "チェックしています…";
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    const report = await checkFile(file.name, bytes);
    currentBytes = bytes;
    showReport(report);
  } catch (e) {
    console.error(e);
    showFailure(file.name, e);
  }
}

input.addEventListener("change", () => {
  const file = input.files?.[0];
  if (file) void load(file);
  input.value = ""; // 同じファイルをもう一度選んでもチェックし直せるように
});

drop.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    input.click();
  }
});

// ページのどこに落としても受け取る（ブラウザがファイルを開いてしまわないように）
let dragDepth = 0;
window.addEventListener("dragenter", (e) => {
  e.preventDefault();
  dragDepth++;
  drop.classList.add("is-over");
});
window.addEventListener("dragleave", () => {
  dragDepth = Math.max(0, dragDepth - 1);
  if (!dragDepth) drop.classList.remove("is-over");
});
window.addEventListener("dragover", (e) => e.preventDefault());
window.addEventListener("drop", (e) => {
  e.preventDefault();
  dragDepth = 0;
  drop.classList.remove("is-over");
  const file = e.dataTransfer?.files?.[0];
  if (file) void load(file);
});

// ---- 結果のコピー・保存 -------------------------------------------------------

function reportText(report: Report): string {
  return report.toText(`${APP_TITLE} ブラウザ版 ${WEB_VERSION}（判定は v${ENGINE_VERSION} と同じ）`,
    (f) => ({ message: f.message, steps: f.fix_steps }));
}

/** ファイルを利用者のパソコンに保存させる（ダウンロード）。外へは送らない */
function download(data: BlobPart, type: string, name: string): void {
  const a = el("a");
  a.href = URL.createObjectURL(new Blob([data], { type }));
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

$("copy").addEventListener("click", async () => {
  if (!current) return;
  const text = reportText(current);
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    // クリップボードの機能が使えない環境向け
    const ta = el("textarea");
    ta.value = text;
    document.body.append(ta);
    ta.select();
    document.execCommand("copy");
    ta.remove();
  }
  toast("結果をコピーしました");
});

$("save").addEventListener("click", () => {
  if (!current) return;
  // Windows のメモ帳で文字化けしないよう、先頭に BOM を付ける（Python 版の utf-8-sig と同じ）
  download("﻿" + reportText(current).replace(/\n/g, "\r\n"), "text/plain;charset=utf-8",
    `${splitName(current.fileName)[0]}_チェック結果.txt`);
  toast("結果を保存しました");
});

// ---- 使い方 -----------------------------------------------------------------

const help = $("help");
const openHelp = () => {
  help.hidden = false;
  $("help-close").focus();
};
const closeHelp = () => {
  help.hidden = true;
  $("help-open").focus();
};
$("help-open").addEventListener("click", openHelp);
$("help-close").addEventListener("click", closeHelp);
help.addEventListener("click", (e) => {
  if (e.target === help) closeHelp();
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !help.hidden) closeHelp();
});

// ---- 修正版を作成（Windows 版の「修正版を作成」と同じ流れ） ---------------------------

const DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const fixBox = $("fix");
const fixBody = $("fix-body");
const fixFoot = $("fix-foot");
let fixBusy = false;

function fixableFindings(report: Report): Finding[] {
  return [...report.errors, ...report.warnings].filter((f) => f.auto_fixable);
}

function button(text: string, primary: boolean, onClick: () => void): HTMLButtonElement {
  const b = el("button", primary ? undefined : "sub", text);
  b.type = "button";
  b.addEventListener("click", onClick);
  return b;
}

function closeFix(): void {
  if (fixBusy) return;
  fixBox.hidden = true;
  $("fix-open").focus();
}

function openFix(): void {
  if (!current || !currentBytes) return;
  const report = current;
  const bytes = currentBytes;
  const options = optionsFor(report);
  const fitFinding = report.findings.find((f) => f.id === "DISTRIBUTE") ?? null;
  $("fix-title").textContent = "修正版を作成";
  fixBody.replaceChildren(el("p", "fix-lead",
    "元のファイルはそのまま残し、直したコピー（修正版）を作ります。作った修正版は、結果を確かめてから保存（ダウンロード）できます。"));

  // 文字の均等割り付け：配置が変わるため、直し方を必ず選んでもらう（初期状態は未選択）
  const fitInputs: HTMLInputElement[] = [];
  if (fitFinding) {
    const box = el("div", "fix-fit");
    box.append(el("h3", undefined, "文字の均等割り付けの直し方を選んでください（必須）"));
    let targets = fitFinding.locations.slice(0, 5).map((loc) => `「${loc.snippet}」`).join("、");
    if (fitFinding.locations.length > 5) targets += " ほか";
    box.append(el("p", undefined, `対象：${targets}。均等割り付けを直すと、項目名の幅や位置が変わることがあります。` +
      "どの方法を選んでも、修正後に必ず配置を確認してください。"));
    for (const [mode, label] of FIT_TEXT_MODES) {
      const row = el("label", "fix-choice");
      const radio = el("input");
      radio.type = "radio";
      radio.name = "fit-mode";
      radio.value = mode;
      fitInputs.push(radio);
      row.append(radio, el("span", undefined, label + (mode === FIT_TEXT_SPACES ? "（おすすめ）" : "")));
      box.append(row);
    }
    fixBody.append(box);
  }

  const checks = new Map<FixKey, HTMLInputElement>();
  const manual = [...report.errors, ...report.warnings].filter((f) => !f.auto_fixable || f.partial_fix);
  if (options.length || manual.length || !fitFinding) {
    fixBody.append(el("h3", undefined, options.length ? "行う修正" : "注意事項"));
    for (const key of options) {
      const row = el("label", "fix-choice");
      const box = el("input");
      box.type = "checkbox";
      box.checked = FIX_DEFAULTS[key];
      checks.set(key, box);
      row.append(box, el("span", undefined, FIX_LABELS[key]));
      fixBody.append(row);
      const note = FIX_NOTES[key];
      if (note) fixBody.append(el("p", "fix-choice-note", `初期状態はオフ：${note}`));
    }
    const notes: string[] = [];
    if (checks.has("hidden_text")) notes.push("隠し文字は削除されます（画面に見えていない文字です）。");
    if (checks.has("revisions")) notes.push("変更履歴は「すべて反映（承諾）」した状態になります。");
    if (manual.length) {
      notes.push("次の項目は自動では直せないため、Wordで手作業が必要です：" +
        manual.slice(0, 4).map((f) => f.title.split("（")[0]).join("、") + (manual.length > 4 ? "ほか" : ""));
    }
    if (notes.length) {
      const ul = el("ul", "fix-notes");
      for (const n of notes) ul.append(el("li", undefined, `※ ${n}`));
      fixBody.append(ul);
    }
  }
  const error = el("p", "fix-error");
  error.hidden = true;
  fixBody.append(error);

  const run = async () => {
    const chosen = fitInputs.find((r) => r.checked);
    const fitMode = chosen ? (chosen.value as FitTextMode) : null;
    if (fitFinding && fitMode === null) {
      error.textContent = "文字の均等割り付けの直し方を選んでください。自動で直す場合も、手作業で直す場合も、修正後に配置を必ず確認してください。";
      error.hidden = false;
      fitInputs[0]?.focus();
      return;
    }
    const requested = fixOptions(Object.fromEntries(Array.from(checks, ([k, c]) => [k, c.checked])));
    fixBusy = true;
    fixBody.replaceChildren(el("p", "busy", "修正版を作成しています…"));
    fixFoot.replaceChildren();
    try {
      const r = await fixFile(report.fileName, bytes, requested, fitMode);
      fixBusy = false;
      showFixResult(r);
    } catch (e) {
      console.error(e);
      fixBusy = false;
      $("fix-title").textContent = "修正版を作成できませんでした";
      fixBody.replaceChildren(el("p", "fix-error", e instanceof Error ? e.message : String(e)));
      fixFoot.replaceChildren(button("閉じる", true, closeFix));
    }
  };
  fixFoot.replaceChildren(button("キャンセル", false, closeFix), button("作成する", true, () => void run()));
  fixBox.hidden = false;
  (fixFoot.lastElementChild as HTMLButtonElement).focus();
}

function showFixResult(r: FixResult): void {
  $("fix-title").textContent = "修正版を作成しました";
  fixBody.replaceChildren(el("p", "fix-lead", `修正版の名前：${r.outputName}（まだ保存していません）`));

  fixBody.append(el("h3", undefined, "行った修正"));
  const ul = el("ul", "fix-actions");
  for (const a of r.actions.length ? r.actions : ["修正できる箇所はありませんでした"]) {
    ul.append(el("li", a.startsWith("※") ? "note" : undefined, a));
  }
  fixBody.append(ul);

  if (r.fitTextChanges.length) {
    const box = el("div", "fix-fit");
    box.append(el("h3", undefined, "必ず確認してください：文字の均等割り付けを直した箇所"));
    const list = el("ul");
    for (const [area, before, after] of r.fitTextChanges.slice(0, 6)) list.append(el("li", undefined, `${area}「${before}」→「${after}」`));
    box.append(list);
    if (r.fitTextChanges.length > 6) box.append(el("p", undefined, `ほか ${r.fitTextChanges.length - 6} 箇所`));
    box.append(el("p", undefined, "修正版を Word で開き、項目名の位置や幅がそろっているかを確認してください。"));
    fixBody.append(box);
  }

  const ok = r.textCheck.ok;
  fixBody.append(el("div", `fix-check ${ok ? "ok" : "ng"}`, ok
    ? "本文の文字：意図した修正のほかに失われた文字はありません"
    : `本文の文字：意図した修正のほかに ${r.textCheck.missingCount} 文字減っています。修正版の内容を必ず確認してください`));
  const after = r.after;
  let counts = `エラー ${after.errors.length} 件・警告 ${after.warnings.length} 件`;
  if (after.incompletes.length) counts += `・検査できなかった部分 ${after.incompletes.length} 件`;
  fixBody.append(el("p", undefined, `修正版の再チェック：${after.verdictText}（${counts}）`));

  const save = () => {
    download(r.output as BlobPart, DOCX_TYPE, r.outputName);
    toast("修正版を保存しました");
  };
  const showAfter = () => {
    fixBox.hidden = true;
    currentBytes = r.output;
    showReport(after);
  };
  fixFoot.replaceChildren(button("閉じる", false, closeFix), button("修正版の結果を見る", false, showAfter),
    button("修正版を保存する", true, save));
  (fixFoot.lastElementChild as HTMLButtonElement).focus();
}

$("fix-open").addEventListener("click", openFix);
$("fix-close").addEventListener("click", closeFix);
fixBox.addEventListener("click", (e) => {
  if (e.target === fixBox) closeFix();
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !fixBox.hidden) closeFix();
});
