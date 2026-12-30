/** クリップボードのHTMLから表を読み取る。DOMParserで解析するため、スクリプトの実行や画像の読み込みは起きない。 */

export interface GridCell {
	text: string;
	/** セル全体がリンクの場合のリンク先 */
	url?: string;
}

export interface HtmlTable {
	rows: GridCell[][];
	/** 結合で隠れる位置と、その値を持つ左上のセルの位置 */
	merged: { row: number; col: number; fromRow: number; fromCol: number }[];
}

export interface HtmlContent {
	tables: HtmlTable[];
	/** 表計算ソフトが作ったHTMLかどうか */
	spreadsheet: boolean;
	/** 表のほかに文章や画像がなく、表が1つだけかどうか */
	onlyTable: boolean;
	/** リンクや太字など、Markdownの表にすると失われる装飾をセルに含むかどうか */
	rich: boolean;
}

/**
 * Excel、Google スプレッドシート、LibreOffice、Numbers（macOS標準のHTML出力）の目印。
 * 本文に書かれた文字と取り違えないように、タグの属性の形で調べる。
 */
const SPREADSHEET = /<[^>]*(?:urn:schemas-microsoft-com:office:excel|content=["']?(?:Excel\.Sheet|Microsoft Excel|LibreOffice|OpenOffice|Cocoa HTML Writer)|data-ccp-|google-sheets-html-origin|data-sheets-)/i;
const BLOCKS = new Set(["P", "DIV", "LI", "H1", "H2", "H3", "H4", "H5", "H6", "PRE"]);
const IGNORED = new Set(["STYLE", "SCRIPT", "TEMPLATE", "NOSCRIPT", "TITLE"]);
const RICH = "a[href],img,ul,ol,pre,code,b,strong,i,em,del,s,input";
const LINK = /^(?:https?|mailto|ftp|file|obsidian):/i;
const MAX_COLS = 16384;

const isText = (n: Node): boolean => n.nodeType === 3;
const isElement = (n: Node): n is Element => n.nodeType === 1;

/** ソース上の折り返しは空白とみなし、<br> と段落の区切りだけを改行にする。 */
function textOf(root: Element): string {
	let out = "";
	let split = false;
	const walk = (node: Node, pre: boolean): void => {
		if (isText(node)) {
			const raw = node.nodeValue ?? "";
			const s = pre ? raw : raw.replace(/[ \t\r\n]+/g, " ");
			if (!s.trim() && split) return;
			if (split && out && !out.endsWith("\n")) out += "\n";
			split = false;
			out += s;
		} else if (isElement(node)) {
			if (IGNORED.has(node.tagName)) return;
			if (node.tagName === "BR") {
				out += "\n";
				split = false;
				return;
			}
			const block = node !== root && BLOCKS.has(node.tagName);
			if (block) split = true;
			const keep = pre || node.tagName === "PRE" || /white-space:\s*(?:pre|break-spaces)/i.test(node.getAttribute("style") ?? "");
			node.childNodes.forEach((c) => walk(c, keep));
			if (block) split = true;
		}
	};
	walk(root, false);
	return out.replace(/\r\n?/g, "\n").replace(/ *\n */g, "\n").replace(/ {2,}/g, " ").replace(/\u00a0/g, " ").replace(/^[ \t\n]+|[ \t\n]+$/g, "");
}

function cellOf(td: Element): GridCell {
	const text = textOf(td);
	const links = td.querySelectorAll("a[href]");
	const url = links.length === 1 ? (links[0].getAttribute("href") ?? "").trim() : "";
	return text && url !== text && LINK.test(url) && textOf(links[0]) === text ? { text, url } : { text };
}

function readTable(table: HTMLTableElement): HtmlTable {
	const rows: GridCell[][] = [];
	const merged: HtmlTable["merged"] = [];
	const taken = new Set<string>();
	// Excelは、列幅を決めるためだけの空の非表示行を末尾に付ける
	const source = [...table.rows].filter((tr) => !(/display:\s*none/i.test(tr.getAttribute("style") ?? "") && !textOf(tr)));
	source.forEach((tr, r) => {
		const row = (rows[r] ??= []);
		let c = 0;
		for (const td of [...tr.cells]) {
			while (taken.has(`${r},${c}`)) c++;
			const width = Math.min(Math.max(1, td.colSpan), Math.max(1, MAX_COLS - c));
			const height = Math.min(td.rowSpan || source.length, source.length - r);
			row[c] = cellOf(td);
			// 隣の空白セルへはみ出した文字も colspan で表されるが、結合ではない
			const overflow = /mso-ignore:\s*colspan/i.test(td.getAttribute("style") ?? "");
			for (let y = r; y < r + height; y++) {
				for (let x = c; x < c + width; x++) {
					if (y === r && x === c) continue;
					taken.add(`${y},${x}`);
					(rows[y] ??= [])[x] = { text: "" };
					if (!overflow) merged.push({ row: y, col: x, fromRow: r, fromCol: c });
				}
			}
			c += width;
		}
	});
	const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
	return { rows: rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? { text: "" })), merged };
}

/** 表の外に、文章や画像があるかどうか。 */
function hasOutside(node: Node): boolean {
	if (isText(node)) return !!node.nodeValue?.replace(/\u00a0/g, " ").trim();
	if (!isElement(node) || node.tagName === "TABLE" || IGNORED.has(node.tagName)) return false;
	return node.tagName === "IMG" || [...node.childNodes].some(hasOutside);
}

export function readHtml(html: string): HtmlContent | null {
	if (!/<table[\s>]/i.test(html)) return null;
	const doc = new DOMParser().parseFromString(html, "text/html");
	const all = [...doc.querySelectorAll("table")];
	// レイアウト用の外側の表は対象にしない
	const inner = all.filter((t) => !t.querySelector("table"));
	const tables = inner.map(readTable).filter((t) => t.rows.length && t.rows[0].length);
	return tables.length ? { tables, spreadsheet: SPREADSHEET.test(html), onlyTable: all.length === 1 && !hasOutside(doc.body), rich: inner.some((t) => t.querySelector(RICH) !== null) } : null;
}
