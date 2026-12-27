import type { ExcelToMdOptions, SheetModel } from "./types";

export interface TableBlock {
	kind: "table";
	/** 出力するシート上の行番号・列番号 */
	rows: number[];
	cols: number[];
}
export interface TextBlock {
	kind: "text";
	row: number;
	col: number;
}
export type Block = TableBlock | TextBlock;

const key = (r: number, c: number): number => r * 16384 + c;

/** 結合範囲の左上以外のセル（値を持たないセル）の集合。極端に大きい結合は値のある範囲に限定する。 */
export function mergedSlaves(sheet: SheetModel, maxRow: number, maxCol: number): Set<number> {
	const set = new Set<number>();
	for (const [r1, c1, r2, c2] of sheet.merges) {
		for (let r = r1; r <= Math.min(r2, maxRow); r++) for (let c = c1; c <= Math.min(c2, maxCol); c++) if (r !== r1 || c !== c1) set.add(key(r, c));
	}
	return set;
}

/** シートを、空白行で区切られた表と、単独セルの見出し・注記に分ける。 */
export function computeBlocks(sheet: SheetModel, opts: ExcelToMdOptions): Block[] {
	const hiddenRow = (r: number): boolean => !opts.includeHiddenCells && !!sheet.rowDims.get(r)?.hidden;
	const hiddenCol = (c: number): boolean => !opts.includeHiddenCells && !!sheet.colDims.get(c)?.hidden;
	const valued = new Map<number, number[]>();
	let maxRow = 0;
	let maxCol = 0;
	for (const [r, cells] of sheet.rows) {
		if (hiddenRow(r)) continue;
		const cols: number[] = [];
		for (const [c, cell] of cells) {
			// 空文字を返す数式（入力待ちの行など）は、表の範囲を広げる根拠にしない
			if ((cell.v === null ? !!cell.f : cell.v !== "") && !hiddenCol(c)) cols.push(c);
		}
		if (!cols.length) continue;
		valued.set(r, cols);
		maxRow = Math.max(maxRow, r);
		for (const c of cols) maxCol = Math.max(maxCol, c);
	}
	if (!valued.size) return [];
	const slaves = mergedSlaves(sheet, maxRow, maxCol);

	if (!opts.removeBlank) {
		const rows = range(1, maxRow).filter((r) => !hiddenRow(r));
		return [{ kind: "table", rows, cols: range(1, maxCol).filter((c) => !hiddenCol(c)) }];
	}

	const groups: number[][] = [];
	let cur: number[] = [];
	const first = [...valued.keys()].reduce((a, b) => Math.min(a, b));
	for (let r = first; r <= maxRow; r++) {
		if (hiddenRow(r)) continue;
		if (valued.has(r)) {
			cur.push(r);
			continue;
		}
		// 縦結合に覆われているだけの行は空白行とみなさず、表を分割しない
		if (cur.length && range(1, maxCol).some((c) => slaves.has(key(r, c)))) continue;
		if (!opts.splitTables) {
			if (cur.length) cur.push(r);
		} else if (cur.length) {
			groups.push(cur);
			cur = [];
		}
	}
	if (cur.length) groups.push(cur);

	const out: Block[] = [];
	for (const group of groups) {
		let rows = group;
		const width = new Set(rows.flatMap((r) => valued.get(r) ?? [])).size;
		if (rows.length === 1 && width === 1) {
			out.push({ kind: "text", row: rows[0], col: valued.get(rows[0])![0] });
			continue;
		}
		// 表の直上にある単独セル（表題や単位の注記）は、列見出しにせず本文として出力する
		if (opts.splitTables && width > 1) {
			let n = 0;
			while (n < rows.length - 1 && valued.get(rows[n])?.length === 1) n++;
			if (n > 0 && (valued.get(rows[n])?.length ?? 0) > 1) {
				for (const r of rows.slice(0, n)) out.push({ kind: "text", row: r, col: valued.get(r)![0] });
				rows = rows.slice(n);
			}
		}
		const used = new Set(rows.flatMap((r) => valued.get(r) ?? []));
		const all = [...used].sort((a, b) => a - b);
		const cols = range(all[0], all[all.length - 1]).filter((c) => !hiddenCol(c) && (used.has(c) || !rows.some((r) => slaves.has(key(r, c)))));
		out.push({ kind: "table", rows, cols });
	}
	return out;
}

export function range(a: number, b: number): number[] {
	return Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
}
