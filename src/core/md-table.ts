/** Markdownの表を作る処理。ファイル変換とクリップボード変換で共用する。 */
import { encodeUrl, escapeCell } from "./inline";

/** 列の配置を表す区切り行のセル */
export type AlignMark = "---" | ":---" | ":---:" | "---:";

export function normalize(s: string): string {
	return s.replace(/\r\n?/g, "\n").replace(/^[ \t]+|[ \t]+$/g, "");
}

/** 値のあるセルの過半数が数値の列は右寄せにする。 */
export function alignMark(numbers: number, filled: number): AlignMark {
	return filled > 0 && numbers * 2 > filled ? "---:" : "---";
}

const WIDE = /[\u1100-\u115f\u2e80-\u303e\u3041-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe6f\uff00-\uff60\uffe0-\uffe6]|\p{Emoji_Presentation}/u;

/** 等幅フォントでの表示幅。全角文字は2文字分と数える。 */
export function displayWidth(s: string): number {
	let n = 0;
	for (const ch of s) n += WIDE.test(ch) ? 2 : 1;
	return n;
}

/** エスケープ済みのセルから表の各行を作る。先頭行が見出し行。pad を指定すると、ソース上の列の幅をそろえる。 */
export function tableLines(rows: string[][], align: AlignMark[], pad = false): string[] {
	const line = (cells: string[]): string => `| ${cells.join(" | ")} |`;
	if (!pad) return [line(rows[0]), `|${align.join("|")}|`, ...rows.slice(1).map(line)];
	const sizes = rows.map((r) => r.map(displayWidth));
	const widths = align.map((_, c) => sizes.reduce((w, r) => Math.max(w, r[c]), 3));
	const padded = rows.map((r, i) => line(r.map((cell, c) => {
		const space = " ".repeat(widths[c] - sizes[i][c]);
		return align[c] === "---:" ? space + cell : cell + space;
	})));
	const marks = align.map((a, c) => (a[0] === ":" ? ":" : "-") + "-".repeat(widths[c]) + (a.endsWith(":") ? ":" : "-"));
	return [padded[0], `|${marks.join("|")}|`, ...padded.slice(1)];
}

/** Markdownに出力するリンク先。ブック内リンクは見出しへのリンクにする。 */
export function linkUrl(link: string): string {
	const internal = /^#?(?:'((?:[^']|'')+)'|([^!']+))!\$?[A-Za-z]+\$?\d+/.exec(link);
	return internal && !/^[a-z]+:/i.test(link) ? "#" + encodeUrl((internal[1] ?? internal[2]).replace(/''/g, "'")) : encodeUrl(link);
}

export function linkMarkup(text: string, link: string): string {
	return `[${text.replace(/\]/g, "\\]") || escapeCell(link)}](${linkUrl(link)})`;
}
