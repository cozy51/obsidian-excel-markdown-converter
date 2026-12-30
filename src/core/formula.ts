import { MAX_COL, MAX_ROW, colName, colNumber } from "./a1";

export interface Ref {
	sheet: string | null;
	kind: "cell" | "cols" | "rows";
	r1: number;
	c1: number;
	r2: number;
	c2: number;
	range: boolean;
	/** 固定記号($)の有無: [行1, 列1, 行2, 列2] */
	abs: [boolean, boolean, boolean, boolean];
}

const SHEET = String.raw`(?:(?:'((?:[^']|'')+)'|([A-Za-z_\u0080-\uFFFF][\w.\u0080-\uFFFF]*))!)?`;
const RE_CELL = new RegExp(SHEET + String.raw`(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?(?![\w(.!\u0080-\uFFFF])`, "y");
const RE_COLS = new RegExp(SHEET + String.raw`(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(.!\u0080-\uFFFF])`, "y");
const RE_ROWS = new RegExp(SHEET + String.raw`(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(.!])`, "y");

function sheetOf(m: RegExpExecArray): string | null {
	return m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? null);
}

function matchRef(src: string, i: number): { ref: Ref; len: number } | null {
	RE_CELL.lastIndex = i;
	let m = RE_CELL.exec(src);
	if (m) {
		const c1 = colNumber(m[4]);
		const r1 = Number(m[6]);
		const range = m[8] !== undefined;
		const c2 = range ? colNumber(m[8]) : c1;
		const r2 = range ? Number(m[10]) : r1;
		if (c1 <= MAX_COL && c2 <= MAX_COL && r1 >= 1 && r2 >= 1 && r1 <= MAX_ROW && r2 <= MAX_ROW) {
			return {
				ref: { sheet: sheetOf(m), kind: "cell", r1, c1, r2, c2, range, abs: [!!m[5], !!m[3], !!m[9], !!m[7]] },
				len: m[0].length,
			};
		}
	}
	RE_COLS.lastIndex = i;
	m = RE_COLS.exec(src);
	if (m) {
		return {
			ref: { sheet: sheetOf(m), kind: "cols", r1: 1, r2: MAX_ROW, c1: colNumber(m[4]), c2: colNumber(m[6]), range: true, abs: [false, !!m[3], false, !!m[5]] },
			len: m[0].length,
		};
	}
	RE_ROWS.lastIndex = i;
	m = RE_ROWS.exec(src);
	if (m) {
		return {
			ref: { sheet: sheetOf(m), kind: "rows", r1: Number(m[4]), r2: Number(m[6]), c1: 1, c2: MAX_COL, range: true, abs: [!!m[3], false, !!m[5], false] },
			len: m[0].length,
		};
	}
	return null;
}

export type FormulaPart = { t: "ref"; ref: Ref } | { t: "str"; text: string } | { t: "raw"; text: string };

/** 数式をセル参照・文字列リテラル・その他に分解する。文字列内の参照風の文字は参照とみなさない。 */
export function parseFormula(src: string): FormulaPart[] {
	const out: FormulaPart[] = [];
	let raw = "";
	const flush = (): void => {
		if (raw) out.push({ t: "raw", text: raw });
		raw = "";
	};
	let i = 0;
	while (i < src.length) {
		const ch = src[i];
		if (ch === '"') {
			let j = i + 1;
			while (j < src.length && !(src[j] === '"' && src[j + 1] !== '"')) j += src[j] === '"' ? 2 : 1;
			flush();
			out.push({ t: "str", text: src.slice(i, j + 1) });
			i = j + 1;
			continue;
		}
		if (ch === "[") {
			// 構造化参照や外部ブック参照の角括弧内は参照として扱わない
			let depth = 0;
			let j = i;
			do {
				if (src[j] === "[") depth++;
				else if (src[j] === "]") depth--;
				j++;
			} while (depth > 0 && j < src.length);
			raw += src.slice(i, j);
			i = j;
			continue;
		}
		if (!/[\w.!\u0080-\uFFFF\]]/.test(src[i - 1] ?? "")) {
			const hit = matchRef(src, i);
			if (hit) {
				flush();
				out.push({ t: "ref", ref: hit.ref });
				i += hit.len;
				continue;
			}
		}
		raw += ch;
		i++;
	}
	flush();
	return out;
}

export function quoteSheet(name: string): string {
	const bare = /^[A-Za-z_\u3040-\u30FF\u4E00-\u9FFF][\w\u3040-\u30FF\u4E00-\u9FFF]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^r\d*c?\d*$|^c\d*$/i.test(name);
	return bare ? name : `'${name.replace(/'/g, "''")}'`;
}

export function refText(r: Ref): string {
	const d = (b: boolean): string => (b ? "$" : "");
	const head = r.sheet === null ? "" : quoteSheet(r.sheet) + "!";
	if (r.kind === "cols") return `${head}${d(r.abs[1])}${colName(r.c1)}:${d(r.abs[3])}${colName(r.c2)}`;
	if (r.kind === "rows") return `${head}${d(r.abs[0])}${r.r1}:${d(r.abs[2])}${r.r2}`;
	const a = `${d(r.abs[1])}${colName(r.c1)}${d(r.abs[0])}${r.r1}`;
	return head + (r.range ? `${a}:${d(r.abs[3])}${colName(r.c2)}${d(r.abs[2])}${r.r2}` : a);
}

/** すべての参照を変換する。fn が null を返した参照は #REF! になる。 */
export function mapFormula(src: string, fn: (r: Ref) => Ref | null): string {
	return parseFormula(src)
		.map((p) => {
			if (p.t !== "ref") return p.text;
			const mapped = fn(p.ref);
			return mapped ? refText(mapped) : "#REF!";
		})
		.join("");
}

/** 別ブックへの参照（[1]Sheet1!A1 など）を含むか。 */
export function hasExternalRef(src: string): boolean {
	return parseFormula(src).some((p) => p.t === "raw" && /\[[^\]]*\][^\s'"!(),;+*/^&=<>%-]*!|\[\d+\]!/.test(p.text)) || /'[^']*\[[^\]]+\][^']*'!/.test(src);
}

/** テーブル名[列名] のような構造化参照が残っているか。 */
export function hasStructuredRef(src: string): boolean {
	return parseFormula(src).some((p) => p.t === "raw" && p.text.includes("["));
}

/* ---------- Power Tables（データ属性 data-f）との相互変換 ---------- */

const PT_SAFE = new Set(
	("SUM AVERAGE MIN MAX MEDIAN PRODUCT SUMPRODUCT POWER SQRT INT MOD ABS ROUND ROUNDUP ROUNDDOWN COUNT COUNTA COUNTBLANK " +
		"IF IFS IFERROR AND OR NOT SUMIF COUNTIF AVERAGEIF SUMIFS COUNTIFS AVERAGEIFS XLOOKUP VLOOKUP MATCH INDEX").split(" ")
);
const XLFN = /\b_xlfn\.(?:_xlws\.)?/g;
const NEW_FUNCS = /(^|[^\w.])(XLOOKUP|IFS|SWITCH|CONCAT)(?=\s*\()/gi;

export interface TableCoords {
	sheet: string;
	/** シートの行・列番号 → 表内の位置（1始まり、見出し行が1） */
	row: Map<number, number>;
	col: Map<number, number>;
	/** 参照先のセルをPower Tablesが同じ値として読めるか */
	readable: (r: number, c: number) => boolean;
	/** 表に出力していないが値を持つセルか */
	hasValue: (r: number, c: number) => boolean;
}

/**
 * Excelの数式をPower Tablesの表内座標へ変換する。Power Tablesが同じ結果を再計算できると
 * 確信できない数式は null を返す（正しい計算結果がエラー値で上書きされるのを防ぐ）。
 */
export function toPowerTables(src: string, t: TableCoords, self: [r: number, c: number]): string | null {
	const parts = parseFormula(src.replace(XLFN, ""));
	let out = "=";
	for (const p of parts) {
		if (p.t === "str") {
			const body = p.text.slice(1, -1);
			if (/['"|<>\\`$%*_~&]/.test(body)) return null;
			out += `'${body}'`;
			continue;
		}
		if (p.t === "raw") {
			if (/[[\]{}#@!;|\\]/.test(p.text)) return null;
			for (const m of p.text.matchAll(/[A-Za-z_\u0080-\uFFFF][\w.\u0080-\uFFFF]*/g)) {
				const isCall = /^\s*\(/.test(p.text.slice(m.index + m[0].length));
				if (!isCall || !PT_SAFE.has(m[0].toUpperCase())) return null;
			}
			out += p.text.replace(/\s+/g, " ");
			continue;
		}
		const r = p.ref;
		if (r.kind !== "cell" || (r.sheet !== null && r.sheet !== t.sheet)) return null;
		const rows = [t.row.get(r.r1), t.row.get(r.r2)];
		const cols = [t.col.get(r.c1), t.col.get(r.c2)];
		if (rows[0] === undefined || rows[1] === undefined || cols[0] === undefined || cols[1] === undefined) return null;
		if (cols[0] > 702 || cols[1] > 702) return null;
		if ((Math.abs(r.r2 - r.r1) + 1) * (Math.abs(r.c2 - r.c1) + 1) > 200000) return null;
		for (let y = Math.min(r.r1, r.r2); y <= Math.max(r.r1, r.r2); y++) {
			for (let x = Math.min(r.c1, r.c2); x <= Math.max(r.c1, r.c2); x++) {
				if (y === self[0] && x === self[1]) return null;
				const inside = t.row.has(y) && t.col.has(x);
				if (inside ? !t.readable(y, x) : t.hasValue(y, x)) return null;
			}
		}
		out += refText({ ...r, sheet: null, r1: rows[0], r2: rows[1], c1: cols[0], c2: cols[1] });
	}
	return out;
}

/** Power Tablesの数式をExcelの数式へ戻す。循環参照や表外参照になる場合は null。 */
export function fromPowerTables(src: string, rows: number[], cols: number[], self: [r: number, c: number]): string | null {
	// data-f の中では二重引用符が一重引用符に置き換えられている
	const text = src
		.replace(/^=/, "")
		.replace(/\\\|/g, "|")
		.replace(/'([^']*)'/g, '"$1"')
		.replace(/(^|[^\w.])AVG(?=\s*\()/gi, "$1AVERAGE");
	if (/(?:^|[^\w.])SPARKLINE\s*\(/i.test(text) || text.includes("#REF!")) return null;
	let ok = true;
	const mapped = mapFormula(text, (r) => {
		const r1 = r.kind === "cols" ? rows[0] : rows[r.r1 - 1];
		const r2 = r.kind === "cols" ? rows[rows.length - 1] : rows[Math.min(r.r2, rows.length) - 1];
		const c1 = r.kind === "rows" ? cols[0] : cols[r.c1 - 1];
		const c2 = r.kind === "rows" ? cols[cols.length - 1] : cols[r.c2 - 1];
		if (r.sheet !== null || r1 === undefined || r2 === undefined || c1 === undefined || c2 === undefined) {
			ok = false;
			return null;
		}
		const n: Ref = { ...r, kind: "cell", r1, r2, c1, c2 };
		if (self[0] >= Math.min(r1, r2) && self[0] <= Math.max(r1, r2) && self[1] >= Math.min(c1, c2) && self[1] <= Math.max(c1, c2)) ok = false;
		return n;
	});
	return ok ? mapped.replace(NEW_FUNCS, (_, before: string, f: string) => `${before}_xlfn.${f.toUpperCase()}`) : null;
}
