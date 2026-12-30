/** Markdownの表を、表計算ソフトに貼り付けられるTSVとHTMLに変換する。 */
import { toTsv } from "../core/delimited";
import { inferValue } from "../core/infer";
import { parseInline, parsePtb } from "../core/inline";
import type { ClipboardContent } from "./to-markdown";
import type { GridCell } from "./html-table";

/** Markdownのセルを表示される文字に戻す。Power Tables形式の数式は、計算結果だけを使う。 */
export function plainCell(raw: string): GridCell {
	const p = parseInline(parsePtb(raw).inner);
	const text = p.text || p.images.map((i) => i.split("|")[0]).join(" ");
	const link = p.links.length === 1 && p.links[0].text === p.text && /^(?:https?|mailto):/i.test(p.links[0].url) ? p.links[0].url : undefined;
	return link ? { text, url: link } : { text };
}

/** 貼り付けると数式として実行されるおそれのある文字かどうか。負の数と、記号だけのセルは除く。 */
export function isFormulaLike(text: string): boolean {
	const s = text.trimStart();
	return /^[=+\-@＝＋－＠]/.test(s) && !/^[+-]?[\d,]*\.?\d+%?$/.test(s) && inferValue(s).t === "s" && /[\p{L}\p{N}]/u.test(s);
}

/** 先頭のゼロや「1-2」のように、Excelが数値や日付へ変えてしまう文字かどうか。 */
function needsText(text: string): boolean {
	return isFormulaLike(text) || (/\d/.test(text) && inferValue(text).t === "s");
}

const escapeHtml = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function htmlCell({ text, url }: GridCell, safe: boolean): string {
	const body = escapeHtml(text).replace(/ {2}/g, " &nbsp;").replace(/\n/g, '<br style="mso-data-placement:same-cell">');
	const linked = url ? `<a href="${escapeHtml(url)}">${body}</a>` : body;
	if (!safe || !needsText(text)) return `<td>${linked}</td>`;
	// 「文字列」の指定は、Excelは mso-number-format、LibreOfficeは sdnum、Google スプレッドシートは
	// data-sheets-value で行う。どれも読まないソフトでも数式にならないように、Office以外では先頭に
	// アポストロフィを付ける
	const guard = isFormulaLike(text) ? "<![if !mso]>'<![endif]>" : "";
	return `<td style="mso-number-format:'\\@'" sdnum="1033;0;@" data-sheets-value="${escapeHtml(JSON.stringify({ 1: 2, 2: text }))}">${guard}${linked}</td>`;
}

/** 表の間は空白行で区切る。見出しのない表（空の見出し行）は、見出し行を除く。 */
export function tablesToClipboard(tables: string[][][], safe: boolean): ClipboardContent {
	const rows: GridCell[][] = [];
	for (const t of tables) {
		const cells = t.map((r) => r.map(plainCell));
		if (cells.length > 1 && cells[0].every((c) => !c.text)) cells.shift();
		if (rows.length) rows.push([]);
		rows.push(...cells);
	}
	const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
	const full = rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? { text: "" }));
	return {
		text: toTsv(full.map((r) => r.map((c) => (safe && isFormulaLike(c.text) ? "'" + c.text : c.text)))),
		html: `<html><head><meta charset="utf-8"></head><body><table>${full.map((r) => `<tr>${r.map((c) => htmlCell(c, safe)).join("")}</tr>`).join("")}</table></body></html>`,
	};
}
