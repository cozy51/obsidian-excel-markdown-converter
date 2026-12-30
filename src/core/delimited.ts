/** CSVとTSVの読み書き。ファイル変換とクリップボード変換で共用する。 */

interface DelimitedOptions {
	delimiter: string;
	/**
	 * 表計算ソフトがクリップボードに入れるTSV用の読み方。Excelは、タブか改行を含むセルだけを引用符で囲み、
	 * `"abc"` のような値はそのまま出力するため、囲みと判断できない引用符は文字として残す。
	 */
	literalQuotes?: boolean;
}

/** 囲みとして扱える引用符なら、閉じ引用符の位置を返す。 */
function closingQuote(text: string, start: number, delimiter: string): number {
	let special = false;
	for (let i = start + 1; i < text.length; i++) {
		const ch = text[i];
		if (ch === "\n" || ch === delimiter) special = true;
		if (ch !== '"') continue;
		if (text[i + 1] === '"') {
			special = true;
			i++;
			continue;
		}
		const next = text[i + 1];
		return special && (next === undefined || next === delimiter || next === "\n" || next === "\r") ? i : -1;
	}
	return -1;
}

export function parseDelimited(text: string, { delimiter, literalQuotes = false }: DelimitedOptions): string[][] {
	const rows: string[][] = [];
	let row: string[] = [];
	let cur = "";
	let quoted = false;
	let any = false;
	for (let i = 0; i < text.length; i++) {
		const ch = text[i];
		if (quoted) {
			if (ch !== '"') cur += ch;
			else if (text[i + 1] === '"') {
				cur += '"';
				i++;
			} else quoted = false;
			continue;
		}
		if (ch === '"' && cur === "" && (!literalQuotes || closingQuote(text, i, delimiter) > 0)) {
			quoted = true;
			any = true;
		} else if (ch === delimiter) {
			row.push(cur);
			cur = "";
			any = true;
		} else if (ch === "\n" || ch === "\r") {
			if (ch === "\r" && text[i + 1] === "\n") i++;
			row.push(cur);
			rows.push(row);
			row = [];
			cur = "";
			any = false;
		} else {
			cur += ch;
			any = true;
		}
	}
	if (any || cur) rows.push([...row, cur]);
	return rows;
}

/** 先頭行に最も多く現れる区切り文字を選んで読み取る。 */
export function parseCsv(text: string): string[][] {
	const first = text.split(/\r?\n/, 1)[0];
	const count = (d: string): number => first.split(d).length;
	return parseDelimited(text, { delimiter: [",", "\t", ";"].reduce((a, b) => (count(b) > count(a) ? b : a)) });
}

export function parseTsv(text: string): string[][] {
	return parseDelimited(text, { delimiter: "\t", literalQuotes: true });
}

/** 表計算ソフトに貼り付けられるTSVにする。タブ・改行・先頭の引用符を含むセルは引用符で囲む。 */
export function toTsv(rows: string[][]): string {
	return rows.map((r) => r.map((c) => (/[\t\r\n]|^"/.test(c) ? `"${c.replace(/"/g, '""')}"` : c)).join("\t")).join("\r\n");
}
