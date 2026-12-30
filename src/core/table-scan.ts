/** Markdownの表の行を読み、文書中の表の位置を調べる処理。 */

/** 表の1行を、GFMの規則（\| は区切りではない）に従ってセルへ分割する。 */
export function splitRow(line: string): string[] {
	const cells: string[] = [];
	let cur = "";
	for (let i = 0; i < line.length; i++) {
		if (line[i] === "\\" && i + 1 < line.length) {
			cur += line[i] + line[++i];
		} else if (line[i] === "|") {
			cells.push(cur);
			cur = "";
		} else cur += line[i];
	}
	cells.push(cur);
	if (cells[0].trim() === "") cells.shift();
	if (cells.length > 1 && cells[cells.length - 1].trim() === "") cells.pop();
	return cells.map((c) => c.replace(/^[ \t]+|[ \t]+$/g, ""));
}

export interface LineRange {
	from: number;
	/** 最後の行（この行を含む） */
	to: number;
}

const QUOTE = /^(?:\s{0,3}>\s?)+/;
const DELIMITER = /^\s*\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$/;
/** 空行がなくても表を終わらせる、別のブロックの始まり */
const OTHER_BLOCK = /^\s{0,3}(?:#{1,6}\s|`{3}|~{3}|[-*+]\s|\d+[.)]\s|<!--|(?:-\s*){3,}$)/;

/** 引用・コールアウトの行頭記号 */
export const quotePrefix = (line: string): string => QUOTE.exec(line)?.[0] ?? "";
const unquote = (line: string): string => line.slice(quotePrefix(line).length);

/** 指定した行を含む表の範囲を返す。引用・コールアウト・リストの中の表も対象にする。 */
export function tableAt(lines: string[], line: number): LineRange | null {
	const quoted = (i: number): boolean => quotePrefix(lines[i]) !== "";
	const inside = (i: number): boolean => i >= 0 && i < lines.length && quoted(i) === quoted(line) && unquote(lines[i]).trim() !== "";
	if (!inside(line)) return null;
	let top = line;
	while (inside(top - 1)) top--;
	for (let i = top; inside(i + 1); i++) {
		const [head, mark] = [unquote(lines[i]), unquote(lines[i + 1])];
		if (!head.includes("|") || !mark.includes("|") || !DELIMITER.test(mark) || splitRow(head.trim()).length !== splitRow(mark.trim()).length) continue;
		let to = i + 1;
		while (inside(to + 1) && !OTHER_BLOCK.test(unquote(lines[to + 1]))) to++;
		if (line < i) return null;
		if (line <= to) return { from: i, to };
		i = to;
	}
	return null;
}

/** 表の行を、エスケープを解除する前のセルに分ける。only を指定すると、その範囲の行だけを返す。区切り行は含めない。 */
export function tableCells(lines: string[], table: LineRange, only: LineRange = table): string[][] {
	const out: string[][] = [];
	for (let i = Math.max(table.from, only.from); i <= Math.min(table.to, only.to); i++) {
		if (i !== table.from + 1) out.push(splitRow(unquote(lines[i]).trim()));
	}
	return out;
}

const LIST_ITEM = /^(\s*(?:[-*+]|\d+[.)])\s+)\S/;
/** 行頭の空白の幅。タブは4の倍数の位置まで進める。 */
function indentOf(text: string): number {
	let n = 0;
	for (const ch of text) {
		if (ch === "\t") n += 4 - (n % 4);
		else if (ch === " ") n++;
		else break;
	}
	return n;
}

/** 字下げで表すコードブロックの行かどうか。リストの中では、項目の本文の位置からの字下げで判断する。 */
function isIndentedCode(lines: string[], line: number, start: number): boolean {
	const quoted = quotePrefix(lines[line]) !== "";
	const inside = (i: number): boolean => i >= start && i < lines.length && (quotePrefix(lines[i]) !== "") === quoted;
	const text = (i: number): string => unquote(lines[i]);
	const blank = (i: number): boolean => text(i).trim() === "";
	if (blank(line)) {
		let up = line;
		let down = line;
		while (inside(up) && blank(up)) up--;
		while (inside(down) && blank(down)) down++;
		return inside(up) && inside(down) && isIndentedCode(lines, up, start) && isIndentedCode(lines, down, start);
	}
	// 字下げのコードは段落の途中からは始まらないため、ひと続きの行の先頭で判断する
	const begins = (i: number): boolean => !inside(i - 1) || blank(i - 1) || /^\s{0,3}#{1,6}\s/.test(text(i - 1));
	let top = line;
	while (!begins(top)) top--;
	const indent = indentOf(text(top));
	if (indent < 4) return false;
	let limit = indent;
	for (let i = top - 1; inside(i) && limit > 0; i--) {
		if (blank(i)) continue;
		const item = LIST_ITEM.exec(text(i));
		const content = item ? indentOf(item[1].replace(/[^\s]/g, " ")) : 0;
		if (item && content <= limit) return indent - content >= 4;
		if (begins(i)) limit = Math.min(limit, indentOf(text(i)));
	}
	return true;
}

/** 表に変換してはいけない場所（プロパティ、コードブロック、数式ブロック）かどうか。 */
export function isLiteralBlock(lines: string[], line: number): boolean {
	let start = 0;
	if (/^---\s*$/.test(lines[0] ?? "")) {
		const end = lines.findIndex((l, i) => i > 0 && /^---\s*$/.test(l));
		if (end > 0) {
			if (line <= end) return true;
			start = end + 1;
		}
	}
	let open: { mark: string; quoted: boolean } | null = null;
	for (let i = start; i <= line; i++) {
		const quoted = quotePrefix(lines[i]) !== "";
		const text = unquote(lines[i]);
		if (open && open.quoted && !quoted) open = null;
		if (open) {
			const closed: boolean = open.mark === "$$" ? text.includes("$$") : text.trim().length >= open.mark.length && [...text.trim()].every((c) => c === open?.mark[0]);
			if (closed) {
				if (i === line) return true;
				open = null;
			}
			continue;
		}
		const fence = /^\s*(?:(?:[-*+]|\d+[.)])\s+)*(`{3,}(?=[^`]*$)|~{3,}|\$\$(?!.*\$\$))/.exec(text);
		if (fence) open = { mark: fence[1], quoted };
	}
	return open !== null || isIndentedCode(lines, line, start);
}

/** 文字列の中にMarkdownの表があるかどうか。 */
export function hasMarkdownTable(text: string): boolean {
	const lines = text.split(/\r\n?|\n/);
	return lines.some((l, i) => i > 0 && l.includes("|") && DELIMITER.test(unquote(l)) && tableAt(lines, i) !== null);
}
