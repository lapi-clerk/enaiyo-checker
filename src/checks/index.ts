// 判定項目の一覧と、ファイル 1 つを検査する入口（Python 版 checks/__init__.py）
//
// 各チェック関数は Report に Finding を追加する。ID は Python 版と共通。

import { DocxPackage, NotDocxError } from "../docx.ts";
import { Finding, Report } from "../model.ts";
import { CheckContext } from "./context.ts";
import {
  check_alt_chunks, check_environment, check_file_basics, check_file_size, check_macros_and_links, check_protection,
  check_strict, check_template_mark, splitName,
} from "./file.ts";
import {
  check_char_spacing, check_decorations, check_distribute, check_east_asian_layout, check_hidden_text,
  check_link_format_left,
} from "./formatting.ts";
import {
  check_blank_pages, check_frames, check_indent, check_layout, check_line_spacing, check_pages,
} from "./layout.ts";
import {
  check_comments, check_content_controls, check_fields, check_footnotes, check_headers_footers, check_hyperlinks,
  check_math, check_merge_fields, check_misc_info, check_numbering, check_objects, check_revisions, check_tables,
} from "./structure.ts";
import { check_characters, check_font_size, check_fonts, check_special_hyphens, check_symbols } from "./text.ts";

export { TEMPLATE_URL } from "./rules.ts";

type Check = (report: Report, ctx: CheckContext) => void;

// 並び順は Python 版と同じ（結果の並び順が同じになる）
export const ALL_CHECKS: [string, Check][] = [
  ["check_strict", check_strict], ["check_alt_chunks", check_alt_chunks], ["check_file_size", check_file_size],
  ["check_template_mark", check_template_mark],
  ["check_pages", check_pages], ["check_layout", check_layout], ["check_blank_pages", check_blank_pages],
  ["check_hyperlinks", check_hyperlinks], ["check_distribute", check_distribute], ["check_revisions", check_revisions],
  ["check_comments", check_comments], ["check_hidden_text", check_hidden_text],
  ["check_characters", check_characters], ["check_symbols", check_symbols], ["check_fonts", check_fonts],
  ["check_font_size", check_font_size], ["check_decorations", check_decorations],
  ["check_link_format_left", check_link_format_left], ["check_objects", check_objects],
  ["check_math", check_math], ["check_tables", check_tables], ["check_merge_fields", check_merge_fields],
  ["check_fields", check_fields], ["check_char_spacing", check_char_spacing],
  ["check_east_asian_layout", check_east_asian_layout], ["check_content_controls", check_content_controls],
  ["check_frames", check_frames], ["check_indent", check_indent], ["check_line_spacing", check_line_spacing],
  ["check_special_hyphens", check_special_hyphens], ["check_numbering", check_numbering],
  ["check_headers_footers", check_headers_footers], ["check_footnotes", check_footnotes],
  ["check_protection", check_protection], ["check_macros_and_links", check_macros_and_links],
  ["check_environment", check_environment],
  ["check_misc_info", check_misc_info],
];

function errorText(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

/** ファイル（名前と中身）を検査して Report を返す。ファイルはこの中で読むだけで、どこにも送らない */
export async function checkFile(fileName: string, bytes: Uint8Array): Promise<Report> {
  const report = new Report(fileName);
  check_file_basics(report, fileName);
  if (splitName(fileName)[1].toLowerCase() !== ".docx") return report;

  let pkg: DocxPackage;
  try {
    pkg = await DocxPackage.open(bytes);
  } catch (e) {
    if (e instanceof NotDocxError) {
      const ole = bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
      if (ole) {
        report.add(new Finding(
          "FILE_PROTECTED", "error", "パスワードで保護されているか、古い形式のファイルです",
          "読み取りパスワードの付いたファイルや、拡張子だけ .docx に変えた .doc ファイルは送信できません。",
          ["Wordで開き、「ファイル」→「情報」→「文書の保護」でパスワードを解除する",
            "または「名前を付けて保存」で「Word 文書 (*.docx)」を選んで保存し直す"],
        ));
      } else {
        report.add(new Finding(
          "FILE_BROKEN", "error", "Word文書として読み込めませんでした",
          "ファイルが壊れているか、Word 以外のソフトで作られた可能性があります。",
          ["Wordで開けるか確認し、「名前を付けて保存」で .docx として保存し直す"],
        ));
      }
    } else {
      // 想定外の読み込み失敗
      report.add(new Finding("FILE_BROKEN", "error", "Word文書として読み込めませんでした", errorText(e), [], { sensitive: true }));
    }
    return report;
  }

  const ctx = new CheckContext(pkg);
  for (const [name, check] of ALL_CHECKS) {
    try {
      check(report, ctx);
    } catch (e) {
      // 1項目の失敗で全体を止めない
      report.add(new Finding(
        "CHECK_FAILED", "warning", `一部の項目を検査できませんでした（${name}）`,
        `検査中にエラーが起きたため、この項目は問題の有無が分かりません。\n${errorText(e)}`,
        [], { sensitive: true, incomplete: true },
      ));
    }
  }
  if (pkg.isStrict) for (const f of report.findings) f.auto_fixable = false; // Strict 形式は自動修正の対象外
  return report;
}
