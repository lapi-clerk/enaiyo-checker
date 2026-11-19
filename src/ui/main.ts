// 画面の動き。ファイルはブラウザの中で読むだけで、どこにも送らない
// （ページの Content-Security-Policy で外部との通信そのものを禁止している）。
//
// 文書から来た文字（本文・ファイル名など）は textContent でだけ画面に出す（HTML として解釈させない）。

import { checkFile, TEMPLATE_URL } from "../checks/index.ts";
import { splitName } from "../checks/file.ts";
import type { Finding, Report, Verdict } from "../model.ts";
import { APP_TITLE, ENGINE_VERSION, WEB_VERSION } from "../version.ts";
import { messageFor, stepsFor } from "./wording.ts";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const drop = $<HTMLLabelElement>("drop");
const input = $<HTMLInputElement>("file");
const dropTitle = $("drop-title");
const dropSub = $("drop-sub");
const empty = $("empty");
const result = $("result");
const findingsBox = $("findings");

let current: Report | null = null;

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
  d.append(summary);

  const body = el("div", "finding-body");
  const message = messageFor(f);
  if (message) body.append(el("p", "finding-message", message));
  if (f.locations.length) {
    body.append(el("h4", undefined, "見つかった場所"));
    const ul = el("ul");
    for (const loc of f.locations.slice(0, 12)) ul.append(el("li", undefined, loc.format()));
    body.append(ul);
    if (f.locations.length > 12) body.append(el("div", "more", `ほか ${f.locations.length - 12} 箇所`));
  }
  const steps = stepsFor(f);
  if (steps.length) {
    body.append(el("h4", undefined, "Word での直し方"));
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
  $("verdict-counts").textContent = counts;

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
    showReport(await checkFile(file.name, bytes));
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
    (f) => ({ message: messageFor(f), steps: stepsFor(f) }));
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
  const blob = new Blob(["﻿" + reportText(current).replace(/\n/g, "\r\n")], { type: "text/plain;charset=utf-8" });
  const a = el("a");
  a.href = URL.createObjectURL(blob);
  a.download = `${splitName(current.fileName)[0]}_チェック結果.txt`;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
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
