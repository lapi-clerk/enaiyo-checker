// チェック結果のデータ構造（Python 版 enaiyo_checker/model.py と同じ）

export type Severity = "error" | "warning" | "info";

export const SEVERITY_LABEL: Record<Severity, string> = { error: "エラー", warning: "警告", info: "情報" };

/** 検出箇所。area は「本文」「表」「ヘッダー」など、snippet は前後の文字列 */
export class Location {
  area: string;
  snippet: string;
  detail: string;

  constructor(area: string, snippet = "", detail = "") {
    this.area = area;
    this.snippet = snippet;
    this.detail = detail;
  }

  format(redact = false): string {
    const parts = [this.area];
    if (this.snippet && !redact) parts.push(`「${this.snippet}」`);
    if (this.detail && !redact) parts.push(`（${this.detail}）`);
    return parts.join(" ");
  }
}

export interface FindingInit {
  sensitive?: boolean;
  incomplete?: boolean;
  auto_fixable?: boolean;
}

export class Finding {
  id: string;
  severity: Severity;
  title: string;
  message: string;
  fix_steps: string[];
  locations: Location[] = [];
  count = 0;
  auto_fixable = false;
  partial_fix = false; // 自動修正できるのは一部だけ
  sensitive = false; // message に文書由来の文字を含む
  incomplete = false; // チェッカーがこの部分を検査できなかった（問題の有無が不明）

  constructor(id: string, severity: Severity, title: string, message = "", fixSteps: string[] = [], init: FindingInit = {}) {
    this.id = id;
    this.severity = severity;
    this.title = title;
    this.message = message;
    this.fix_steps = fixSteps;
    if (init.sensitive) this.sensitive = true;
    if (init.incomplete) this.incomplete = true;
    if (init.auto_fixable) this.auto_fixable = true;
  }

  toDict() {
    return {
      id: this.id,
      severity: this.severity,
      title: this.title,
      message: this.message,
      fix_steps: this.fix_steps,
      locations: this.locations.map((l) => ({ area: l.area, snippet: l.snippet, detail: l.detail })),
      count: this.count,
      auto_fixable: this.auto_fixable,
      partial_fix: this.partial_fix,
      incomplete: this.incomplete,
    };
  }
}

export type Verdict = "ng" | "incomplete" | "caution" | "ok";

export const VERDICT_TEXT: Record<Verdict, string> = {
  ng: "送信エラーになる可能性が高い項目があります",
  incomplete: "一部を検査できませんでした（「問題なし」とは判定していません）",
  caution: "エラー項目はありませんが、確認が必要な項目があります",
  ok: "問題は見つかりませんでした",
};

export class Report {
  fileName: string;
  findings: Finding[] = [];

  constructor(fileName: string) {
    this.fileName = fileName;
  }

  add(finding: Finding): Finding {
    this.findings.push(finding);
    return finding;
  }

  bySeverity(severity: Severity): Finding[] {
    return this.findings.filter((f) => f.severity === severity);
  }

  get errors(): Finding[] {
    return this.bySeverity("error");
  }

  get warnings(): Finding[] {
    return this.bySeverity("warning").filter((f) => !f.incomplete);
  }

  /** 検査できなかった部分（エラーとは別に扱う） */
  get incompletes(): Finding[] {
    return this.findings.filter((f) => f.incomplete);
  }

  get infos(): Finding[] {
    return this.bySeverity("info");
  }

  get inspectionComplete(): boolean {
    return this.incompletes.length === 0;
  }

  get verdict(): Verdict {
    if (this.errors.length) return "ng";
    if (this.incompletes.length) return "incomplete";
    if (this.warnings.length) return "caution";
    return "ok";
  }

  get verdictText(): string {
    let text = VERDICT_TEXT[this.verdict];
    if (this.verdict === "ng" && this.incompletes.length) text += "（ほかに検査できなかった部分があります）";
    return text;
  }

  get hasAutoFixable(): boolean {
    return this.findings.some((f) => f.auto_fixable && f.severity !== "info");
  }

  ids(): Set<string> {
    return new Set(this.findings.map((f) => f.id));
  }

  get(id: string): Finding | undefined {
    return this.findings.find((f) => f.id === id);
  }

  /** 人が読むためのテキスト（結果のコピー・保存用）。Python 版の to_text と同じ形 */
  toText(title: string, view: (f: Finding) => { message: string; steps: string[] }, maxLocations = 10): string {
    const lines: string[] = [];
    const bar = "=".repeat(60);
    lines.push(bar, title, bar);
    lines.push(`ファイル: ${this.fileName}`);
    lines.push(`判定: ${this.verdictText}`);
    lines.push(
      `（エラー ${this.errors.length}件 / 警告 ${this.warnings.length}件 / ` +
        `検査できなかった部分 ${this.incompletes.length}件 / 情報 ${this.infos.length}件）`,
    );
    lines.push("");
    const groups: [string, Finding[]][] = [
      ["■ エラー（修正が必要）", this.errors],
      ["■ 検査できなかった部分（問題の有無が分かりません）", this.incompletes],
      ["■ 警告（確認が必要）", this.warnings],
      ["■ 情報", this.infos],
    ];
    for (const [head, items] of groups) {
      if (!items.length) continue;
      lines.push(head, "-".repeat(60));
      for (const f of items) {
        lines.push(`● ${f.title}`);
        const { message, steps } = view(f);
        if (message) for (const m of message.split("\n")) lines.push(`   ${m}`);
        if (f.locations.length) {
          lines.push("   検出箇所:");
          for (const loc of f.locations.slice(0, maxLocations)) lines.push(`    ・${loc.format()}`);
          const rest = f.locations.length - maxLocations;
          if (rest > 0) lines.push(`    ・ほか ${rest} 箇所`);
        }
        if (steps.length) {
          lines.push("   直し方:");
          steps.forEach((step, i) => lines.push(`    ${i + 1}. ${step}`));
        }
        lines.push("");
      }
    }
    lines.push(bar);
    lines.push("※ 最終的な判定は e内容証明の「文書確認」画面で行ってください。");
    return lines.join("\n");
  }

  toDict() {
    return {
      file: this.fileName,
      verdict: this.verdict,
      verdict_text: this.verdictText,
      inspection_complete: this.inspectionComplete,
      counts: {
        error: this.errors.length,
        warning: this.warnings.length,
        incomplete: this.incompletes.length,
        info: this.infos.length,
      },
      findings: this.findings.map((f) => f.toDict()),
    };
  }
}
