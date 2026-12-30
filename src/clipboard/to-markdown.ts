/** クリップボードの内容を判定し、Markdownの表に変換する。 */
import { parseCsv, parseTsv } from "../core/delimited";
import { inferValue } from "../core/infer";
import { escapeCell } from "../core/inline";
import { type AlignMark, alignMark, linkMarkup, normalize, tableLines } from "../core/md-table";
import { hasMarkdownTable } from "../core/table-scan";
import type { ExcelToMdOptions } from "../core/types";
import type { ClipboardSettings } from "../settings";
import { type GridCell, type HtmlTable, readHtml } from "./html-table";

export interface ClipboardContent {
	html: string;
	text: string;
}

export type Grid = GridCell[][];
export type TableOptions = Pick<ClipboardSettings, "header" | "keepLineBreaks" | "keepEmptyCells" | "keepEmptyRows" | "alignColumns"> & Pick<ExcelToMdOptions, "mergedCells">;

const blank = (c: GridCell): boolean => c.text.trim() === "";
const toGrid = (rows: string[][]): Grid => rows.map((r) => r.map((text) => ({ text })));

/**
 * HTMLはソースの折り返しと本来の空白を区別できないため、同じ表のTSVがあれば文字はTSVから取る。
 * 行と列の構成、結合、リンクはHTMLを優先する。
 */
function reconcile({ rows, merged }: HtmlTable, text: string, repeat: boolean): Grid {
	const tsv = text ? parseTsv(text) : [];
	if (rows.length === tsv.length + 1 && tsv.length && rows[rows.length - 1].every(blank)) rows.pop();
	if (rows.length === tsv.length && Math.max(...tsv.map((r) => r.length)) === rows[0].length) {
		const bare = (s: string): string => s.replace(/\s+/g, "");
		rows.forEach((r, i) => r.forEach((c, j) => {
			const t = tsv[i][j];
			if (t && t !== c.text && bare(t) === bare(c.text)) c.text = t;
		}));
	}
	if (repeat) for (const m of merged) if (rows[m.row]) rows[m.row][m.col] = rows[m.fromRow][m.fromCol];
	return rows;
}

/** 表計算ソフトのTSVらしいかどうか。字下げにタブを使った文章やコードと区別する。 */
function looksLikeTsv(rows: string[][]): boolean {
	const cols = rows[0]?.length ?? 0;
	return rows.length > 1 && cols > 1 && rows.every((r) => r.length === cols) && rows.some((r) => r[0].trim() !== "");
}

/**
 * 通常の貼り付けのときに、表に変換してよい内容だけを返す。迷う場合は null を返し、通常の貼り付けに任せる。
 * plainOnly は、文字だけのクリップボード（Ctrl+Shift+V や、エディタ・端末からのコピー）を表す。
 */
export function detectTable(content: ClipboardContent, plainOnly: boolean, mergedCells: ExcelToMdOptions["mergedCells"]): Grid | null {
	if (plainOnly || hasMarkdownTable(content.text)) return null;
	let grid: Grid | null = null;
	if (content.html) {
		const h = readHtml(content.html);
		// Webページの表に装飾がある場合は、装飾を保てるObsidian標準の変換に任せる
		if (h?.onlyTable && (h.spreadsheet || !h.rich)) grid = reconcile(h.tables[0], content.text, mergedCells === "repeat");
	} else {
		const rows = parseTsv(content.text);
		if (looksLikeTsv(rows)) grid = toGrid(rows);
	}
	return grid && grid[0].length > 1 && grid.some((r) => !r.every(blank)) ? grid : null;
}

/** 「Markdown表として貼り付け」を選んだときの読み取り。CSVや1列だけのデータも表にする。 */
export function readTables(content: ClipboardContent, mergedCells: ExcelToMdOptions["mergedCells"]): Grid[] {
	const h = content.html ? readHtml(content.html) : null;
	const filled = (g: Grid): boolean => g.some((r) => !r.every(blank));
	if (h) {
		const grids = h.tables.map((t) => reconcile(t, h.tables.length === 1 ? content.text : "", mergedCells === "repeat")).filter(filled);
		if (grids.length) return grids;
	}
	const text = content.text.replace(/^\uFEFF/, "");
	if (!text.trim()) return [];
	if (text.includes("\t")) return [toGrid(parseTsv(text))].filter(filled);
	const csv = parseCsv(text);
	if (csv.every((r) => r.length > 1 || r[0].trim() === "")) return [toGrid(csv)].filter(filled);
	const lines = parseTsv(text);
	// 区切りのない1行だけの文字は表ではない
	return lines.length > 1 ? [toGrid(lines)] : [];
}

/** ^l ^c ^r で始まる見出しは列の配置を指定する（Excel to Markdown Table と同じ書き方）。 */
const ALIGN_PREFIX = /^\^([lcr])/i;
const ALIGN: Record<string, AlignMark> = { l: ":---", c: ":---:", r: "---:" };

/** 表をMarkdownの各行にする。出力する内容がなければ空の配列を返す。 */
export function gridToMarkdown(source: Grid, opts: TableOptions): string[] {
	const width = source.reduce((w, r) => Math.max(w, r.length), 0);
	let grid = source.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? { text: "" }));
	if (!opts.keepEmptyRows) grid = grid.filter((r) => !r.every(blank));
	if (!opts.keepEmptyCells && grid.length) {
		const used = grid[0].map((_, c) => grid.some((r) => !blank(r[c])));
		grid = grid.map((r) => r.filter((_, c) => used[c]));
	}
	if (!grid.length || !grid[0].length) return [];

	const marks: (AlignMark | null)[] = grid[0].map((c) => {
		const m = opts.header ? ALIGN_PREFIX.exec(c.text) : null;
		return m ? ALIGN[m[1].toLowerCase()] : null;
	});
	if (opts.header) grid[0] = grid[0].map((c, i) => (marks[i] ? { ...c, text: c.text.slice(2) } : c));
	else grid.unshift(grid[0].map(() => ({ text: "" })));

	const align = marks.map((mark, c) => {
		if (mark) return mark;
		let filled = 0;
		let numbers = 0;
		for (const r of grid.slice(1)) {
			if (blank(r[c])) continue;
			filled++;
			if (inferValue(r[c].text).t === "n") numbers++;
		}
		return alignMark(numbers, filled);
	});
	const cells = grid.map((r) => r.map(({ text, url }) => {
		const value = normalize(text);
		const md = escapeCell(opts.keepLineBreaks ? value : value.replace(/\s*\n\s*/g, " "));
		return url ? linkMarkup(md, url) : md;
	}));
	return tableLines(cells, align, opts.alignColumns);
}
