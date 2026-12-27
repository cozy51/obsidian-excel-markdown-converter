import ExcelJS from "exceljs";
import * as XLSX from "@e965/xlsx";
import { unzipSync, zipSync } from "fflate";
import { addr, parseAddr, parseRect, rectRef } from "./a1";
import { hasExternalRef, hasStructuredRef, refText } from "./formula";
import { type PackageInfo, type TablePart, inspectPackage, resolveColors } from "./ooxml";
import type { Cell, CellType, Issue, SheetExtras, SheetModel, StyleJson, TextRun, WorkbookModel } from "./types";
import { dateToSerial, displayText, inferValue, isDateFormat } from "./values";

export interface ReadResult {
	model: WorkbookModel;
	issues: Issue[];
}


class StyleTable {
	readonly list: StyleJson[] = [];
	private readonly index = new Map<string, number>();
	private readonly seen = new WeakMap<object, number | undefined>();

	constructor(readonly theme: string[]) {}

	add(style: StyleJson | undefined): number | undefined {
		if (!style) return undefined;
		if (this.seen.has(style)) return this.seen.get(style);
		const clean = resolveColors(JSON.parse(JSON.stringify(style)) as StyleJson, this.theme) as Record<string, unknown>;
		for (const k of Object.keys(clean)) {
			const v = clean[k];
			if (v === undefined || v === null || (typeof v === "object" && Object.keys(v).length === 0)) delete clean[k];
		}
		if (clean.numFmt === "General") delete clean.numFmt;
		const key = JSON.stringify(clean);
		let at: number | undefined;
		if (key !== "{}") {
			at = this.index.get(key);
			if (at === undefined) {
				at = this.list.push(clean) - 1;
				this.index.set(key, at);
			}
		}
		this.seen.set(style, at);
		return at;
	}
}

export async function readExcel(bytes: Uint8Array, ext: string, baseName: string, dateStyle: "iso" | "excel" = "iso"): Promise<ReadResult> {
	switch (ext.toLowerCase()) {
		case "csv":
			return readCsv(bytes, baseName);
		case "xls":
			return readLegacy(bytes, dateStyle);
		default:
			return readXlsx(bytes, dateStyle);
	}
}

/* ---------- xlsx / xlsm ---------- */

/** ExcelJSが読み込めない図形などを取り除いた複製を作る（画像等は別途解析済み）。 */
function stripDrawings(bytes: Uint8Array): Uint8Array {
	const files = unzipSync(bytes, { filter: (f) => !/^xl\/(drawings|charts|media|embeddings|activeX|ctrlProps|pivotTables|pivotCache|slicers|slicerCaches|tables|comments|threadedComments|persons)/.test(f.name) });
	const enc = new TextEncoder();
	const dec = new TextDecoder();
	for (const name of Object.keys(files)) {
		if (/^xl\/worksheets\/_rels\//.test(name)) {
			files[name] = enc.encode(dec.decode(files[name]).replace(/<Relationship\b[^>]*\/(drawing|vmlDrawing|comments|table|pivotTable|slicer|oleObject|control|threadedComment)"[^>]*\/>/g, ""));
		} else if (/^xl\/worksheets\/[^/]+\.xml$/.test(name)) {
			files[name] = enc.encode(dec.decode(files[name]).replace(/<(drawing|legacyDrawing|picture)\b[^>]*\/>/g, "").replace(/<(tableParts|controls|oleObjects)\b[\s\S]*?<\/\1>/g, ""));
		}
	}
	return zipSync(files, { level: 0 });
}

async function readXlsx(bytes: Uint8Array, dateStyle: "iso" | "excel"): Promise<ReadResult> {
	if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error("パスワードで保護されているか、拡張子と内容が異なるファイルです。Excelで保護を解除してから変換してください。");
	let info: PackageInfo;
	try {
		info = inspectPackage(bytes);
	} catch {
		throw new Error("Excelファイルを開けません。ファイルが壊れているか、対応していない形式です。");
	}
	const issues = [...info.issues];
	const load = async (data: Uint8Array): Promise<ExcelJS.Workbook> => {
		const wb = new ExcelJS.Workbook();
		await wb.xlsx.load(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer);
		return wb;
	};
	let wb: ExcelJS.Workbook;
	try {
		wb = await load(bytes);
	} catch {
		try {
			wb = await load(stripDrawings(bytes));
			issues.push({ level: "warn", message: "一部の要素を読み込めなかったため、コメントなどを除いて変換しました。" });
		} catch {
			const legacy = readLegacy(bytes, dateStyle);
			legacy.issues.unshift(...issues, { level: "critical", message: "書式を解析できないファイルのため、値・数式・結合のみを変換しました。" });
			attachParts(legacy.model, info);
			return legacy;
		}
	}

	const styles = new StyleTable(info.theme);
	const tables = new Map<string, TablePart & { sheet: string }>();
	for (const [sheet, parts] of info.sheets) for (const t of parts.tables) tables.set(t.name.toLowerCase(), { ...t, sheet });
	const counts = { formulas: 0, linkedFormula: 0, external: 0, structured: 0, noResult: 0, tables: tables.size, protection: 0 };
	const sheets = wb.worksheets.map((ws) => readSheet(ws, styles, tables, counts, dateStyle));
	if (counts.external) issues.push({ level: "critical", message: `別のブックを参照する数式 ${counts.external} 件は、計算結果の値として変換しました。` });
	if (counts.structured) issues.push({ level: "warn", message: `解釈できない構造化参照を含む数式 ${counts.structured} 件は、計算結果の値として変換しました。` });
	if (counts.noResult && counts.noResult === counts.formulas) issues.push({ level: "warn", message: `数式 ${counts.noResult} 件の計算結果が保存されていないため、数式をそのまま表示します。Excelで開いて保存し直すと結果も変換できます。` });
	else {
		// 他の数式に結果があるなら、結果のない数式は空文字を返したものとみなす
		for (const s of sheets) for (const cells of s.rows.values()) for (const x of cells.values()) if (x.f && x.v === null) Object.assign(x, { t: "s", v: "" });
	}
	if (counts.linkedFormula) issues.push({ level: "warn", message: `数式とハイパーリンクの両方を持つセル ${counts.linkedFormula} 件は、Excelへ戻すときに数式のみを復元します。` });
	if (counts.tables) issues.push({ level: "warn", message: `Excelのテーブル機能 ${counts.tables} 件は通常のセル範囲になります（構造化参照はセル参照へ変換しました）。` });
	if (counts.protection) issues.push({ level: "warn", message: "シートの保護設定は復元されません。" });

	const names = ((wb.definedNames as unknown as { model?: { name: string; ranges: string[] }[] }).model ?? [])
		.filter((n) => !n.name.startsWith("_xlnm.") && n.ranges.length > 0)
		.map((n) => ({ name: n.name, ranges: [...n.ranges] }));
	const model: WorkbookModel = { sheets, styles: styles.list, images: [], names };
	attachParts(model, info);
	return { model, issues };
}

function attachParts(model: WorkbookModel, info: PackageInfo): void {
	model.images = info.images;
	for (const s of model.sheets) {
		const p = info.sheets.get(s.name);
		if (!p) continue;
		s.images = p.images;
		s.charts = p.charts;
		s.shapes = p.shapes;
		if (!s.extras.autoFilter && p.tables[0]) s.extras.autoFilter = p.tables[0].ref;
	}
}

/** テーブル名[列名] 形式の参照を通常のセル参照へ変換する。変換できなければ null。 */
export function resolveStructured(f: string, tables: Map<string, TablePart & { sheet: string }>, sheet: string, row: number, col: number): string | null {
	if (!hasStructuredRef(f)) return f;
	const isName = /[\w.\\\u0080-\uFFFF]/;
	let out = "";
	let i = 0;
	while (i < f.length) {
		if (f[i] === '"') {
			const e = f.indexOf('"', i + 1);
			const end = e < 0 ? f.length : e + 1;
			out += f.slice(i, end);
			i = end;
			continue;
		}
		if (f[i] !== "[") {
			out += f[i++];
			continue;
		}
		let depth = 0;
		let j = i;
		do {
			if (f[j] === "'") j++;
			else if (f[j] === "[") depth++;
			else if (f[j] === "]") depth--;
			j++;
		} while (depth > 0 && j < f.length);
		let k = out.length;
		while (k > 0 && isName.test(out[k - 1])) k--;
		const name = out.slice(k);
		const table = name ? tables.get(name.toLowerCase()) : [...tables.values()].find((t) => t.sheet === sheet && inRect(t.ref, row, col));
		const rect = table && parseRect(table.ref);
		if (!table || !rect) return null;
		const body = f.slice(i + 1, j - 1);
		const items = body.includes("[") ? [...body.matchAll(/\[((?:[^\]']|'.)*)\]/g)].map((m) => m[1]) : [body];
		let thisRow = false;
		let [r1, r2] = [rect[0] + (table.header ? 1 : 0), rect[2] - (table.totals ? 1 : 0)];
		const cols: number[] = [];
		for (let item of items) {
			if (body.startsWith("@") && cols.length === 0) {
				thisRow = true;
				item = item.replace(/^@/, "");
			}
			if (item === "#This Row") thisRow = true;
			else if (item === "#All") [r1, r2] = [rect[0], rect[2]];
			else if (item === "#Headers") r1 = r2 = rect[0];
			else if (item === "#Totals") r1 = r2 = rect[2];
			else if (item === "#Data" || item === "") continue;
			else {
				const at = table.columns.indexOf(item.replace(/'(.)/g, "$1"));
				if (at < 0) return null;
				cols.push(rect[1] + at);
			}
		}
		if (thisRow) r1 = r2 = row;
		const c1 = cols.length ? Math.min(...cols) : rect[1];
		const c2 = cols.length ? Math.max(...cols) : rect[3];
		const range = r1 !== r2 || c1 !== c2;
		out = out.slice(0, k) + refText({ sheet: table.sheet === sheet ? null : table.sheet, kind: "cell", r1, r2, c1, c2, range, abs: [!thisRow, true, !thisRow, true] });
		i = j;
	}
	return out;
}

function inRect(ref: string, r: number, c: number): boolean {
	const x = parseRect(ref);
	return !!x && r >= x[0] && r <= x[2] && c >= x[1] && c <= x[3];
}

function readSheet(
	ws: ExcelJS.Worksheet,
	styles: StyleTable,
	tables: Map<string, TablePart & { sheet: string }>,
	counts: { formulas: number; linkedFormula: number; external: number; structured: number; noResult: number; protection: number },
	dateStyle: "iso" | "excel"
): SheetModel {
	const sheet: SheetModel = { name: ws.name, state: ws.state, rows: new Map(), merges: [], rowDims: new Map(), colDims: new Map(), images: [], charts: [], shapes: [], extras: {} };
	const merges = (ws.model as unknown as { merges?: string[] }).merges ?? [];
	for (const m of merges) {
		const r = parseRect(m);
		if (r) sheet.merges.push(r);
	}
	const valueOf = (v: unknown, fmt: string | undefined): { t: CellType; v: Cell["v"] } => {
		if (v === null || v === undefined) return { t: "z", v: null };
		if (v instanceof Date) return Number.isNaN(v.getTime()) ? { t: "e", v: "#VALUE!" } : { t: "d", v: dateToSerial(v) };
		if (typeof v === "number") return { t: isDateFormat(fmt) ? "d" : "n", v };
		if (typeof v === "boolean") return { t: "b", v };
		if (typeof v === "string") return { t: "s", v };
		if (typeof v === "object" && "error" in v) return { t: "e", v: String((v).error) };
		return { t: "s", v: typeof v === "object" ? JSON.stringify(v) : "" };
	};
	const textOf = (runs: ExcelJS.RichText[]): string => runs.map((r) => r.text ?? "").join("");
	let lastValueRow = 0;
	let lastValueCol = 0;

	ws.eachRow({ includeEmpty: true }, (row, r) => {
		const dim = { ...(row.height ? { h: row.height } : {}), ...(row.hidden ? { hidden: true } : {}) } as { h?: number; hidden?: boolean; s?: number };
		const rowStyle = styles.add((row as unknown as { style?: StyleJson }).style);
		if (rowStyle !== undefined) dim.s = rowStyle;
		if (Object.keys(dim).length) sheet.rowDims.set(r, dim);
		const cells = new Map<number, Cell>();
		row.eachCell({ includeEmpty: false }, (xc, c) => {
			const s = styles.add(xc.style);
			const fmt = xc.numFmt as string | undefined;
			const cell: Cell = { t: "z", v: null, text: "" };
			if (s !== undefined) cell.s = s;
			const raw = xc.value as unknown;
			if (xc.type !== ExcelJS.ValueType.Merge) {
				let runs: ExcelJS.RichText[] | null = null;
				if (raw && typeof raw === "object" && !(raw instanceof Date)) {
					const o = raw as { richText?: ExcelJS.RichText[]; hyperlink?: string; text?: unknown; tooltip?: string; formula?: string; sharedFormula?: string; result?: unknown; ref?: string; shareType?: string };
					if (o.richText) runs = o.richText;
					else if (o.hyperlink !== undefined) {
						cell.link = o.hyperlink;
						if (o.tooltip) cell.tip = o.tooltip;
						const t = o.text as string | { richText?: ExcelJS.RichText[] } | null | undefined;
						if (t && typeof t === "object" && t.richText) runs = t.richText;
						else Object.assign(cell, valueOf(t === null || t === undefined || typeof t === "object" ? (o.hyperlink ?? "") : t, fmt));
						// ExcelJSはリンク付きの数式セルをリンクとしてのみ返すため、元の数式を取り出す
						const linked = (xc.model as unknown as { formula?: string }).formula;
						const lf = linked && !hasExternalRef(linked) ? resolveStructured(linked, tables, ws.name, r, c) : null;
						if (lf && !lf.includes("[")) {
							cell.f = lf;
							counts.linkedFormula++;
						}
					} else if (o.formula !== undefined || o.sharedFormula !== undefined) {
						// xc.value は結果が 0 や FALSE のとき result を省くため、専用のゲッターから読む
						Object.assign(cell, valueOf(xc.result, fmt));
						const f = xc.formula || o.formula || "";
						const resolved = hasExternalRef(f) ? null : resolveStructured(f, tables, ws.name, r, c);
						if (resolved && !resolved.includes("[")) {
							cell.f = resolved;
							if (o.shareType === "array" && o.ref) cell.arr = o.ref;
							counts.formulas++;
							if (cell.v === null) counts.noResult++;
							const link = /^HYPERLINK\(\s*"([^"]+)"/i.exec(resolved);
							if (link) cell.link = link[1];
						} else if (hasExternalRef(f)) counts.external++;
						else counts.structured++;
					} else Object.assign(cell, valueOf(raw, fmt));
				} else Object.assign(cell, valueOf(raw, fmt));
				if (runs) {
					cell.t = "s";
					cell.v = textOf(runs);
					const mapped: TextRun[] = runs.map((x) => (x.font ? { text: x.text, font: x.font } : { text: x.text }));
					cell.runs = resolveColors(mapped, styles.theme);
				}
				if (typeof cell.v === "string") cell.v = cell.v.replace(/\r\n?/g, "\n");
				cell.text = displayText(cell.t, cell.v, fmt, dateStyle);
				const note = xc.note as string | { texts?: ExcelJS.RichText[] } | undefined;
				if (note) cell.note = typeof note === "string" ? note : textOf(note.texts ?? []);
			}
			if (cell.v === "" && !cell.f && !cell.link) {
				cell.t = "z";
				cell.v = null;
			}
			if (cell.t === "z" && cell.s === undefined && !cell.f && !cell.note) return;
			if (cell.v !== null || cell.f || cell.note) {
				lastValueRow = Math.max(lastValueRow, r);
				lastValueCol = Math.max(lastValueCol, c);
			}
			cells.set(c, cell);
		});
		if (cells.size) sheet.rows.set(r, cells);
	});
	for (const m of sheet.merges) {
		lastValueRow = Math.max(lastValueRow, Math.min(m[2], lastValueRow + 100));
		lastValueCol = Math.max(lastValueCol, Math.min(m[3], lastValueCol + 100));
	}
	// 書式だけの広大な空セルは、データの近くにあるものだけを保持する
	for (const [r, cells] of sheet.rows) {
		for (const [c, cell] of cells) if (cell.t === "z" && !cell.f && !cell.note && (r > lastValueRow + 50 || c > lastValueCol + 20)) cells.delete(c);
		if (!cells.size) sheet.rows.delete(r);
	}
	for (const r of sheet.rowDims.keys()) if (r > lastValueRow + 50) sheet.rowDims.delete(r);

	const cols = (ws as unknown as { _columns?: (ExcelJS.Column | undefined)[] })._columns ?? [];
	for (let i = 0; i < Math.min(cols.length, lastValueCol + 20); i++) {
		const col = cols[i];
		if (!col) continue;
		const dim: { w?: number; hidden?: boolean; s?: number } = {};
		if (typeof col.width === "number") dim.w = col.width;
		if (col.hidden) dim.hidden = true;
		const s = styles.add(col.style);
		if (s !== undefined) dim.s = s;
		if (Object.keys(dim).length) sheet.colDims.set(i + 1, dim);
	}
	sheet.extras = readExtras(ws, styles.theme);
	if ((ws as unknown as { sheetProtection?: unknown }).sheetProtection) counts.protection++;
	return sheet;
}

function readExtras(ws: ExcelJS.Worksheet, theme: string[]): SheetExtras {
	const x: SheetExtras = {};
	const clone = <T>(v: T): T => resolveColors(JSON.parse(JSON.stringify(v)) as T, theme);
	if (ws.views?.length) x.views = clone(ws.views);
	const af = ws.autoFilter as unknown;
	if (typeof af === "string") x.autoFilter = af;
	else if (af && typeof af === "object" && "from" in af && "to" in af) {
		const at = (p: unknown): string => (typeof p === "string" ? p : addr((p as { row: number }).row, (p as { column: number }).column));
		x.autoFilter = `${at(af.from)}:${at(af.to)}`;
	}
	const cf = (ws as unknown as { conditionalFormattings?: NonNullable<SheetExtras["conditional"]> }).conditionalFormattings;
	if (cf?.length) x.conditional = clone(cf);
	const dv = (ws as unknown as { dataValidations?: { model?: Record<string, { formulae?: unknown[] }> } }).dataValidations?.model;
	if (dv && Object.keys(dv).length) x.validations = compactValidations(clone(dv));
	if (ws.pageSetup) x.pageSetup = clone(ws.pageSetup);
	if (ws.headerFooter && Object.values(ws.headerFooter).some((v) => typeof v === "string" && v)) x.headerFooter = clone(ws.headerFooter);
	const p = ws.properties;
	if (p?.tabColor) x.tabColor = clone(p.tabColor);
	if (p?.defaultRowHeight && p.defaultRowHeight !== 15) x.defaultRowHeight = p.defaultRowHeight;
	if (p?.defaultColWidth) x.defaultColWidth = p.defaultColWidth;
	return x;
}

/** ExcelJSは入力規則をセル単位に展開するため、縦に連続する同一規則を1つの範囲へまとめ直す。 */
function compactValidations(dv: Record<string, { formulae?: unknown[] }>): Record<string, { formulae?: unknown[] }> {
	const out: Record<string, { formulae?: unknown[] }> = {};
	const cols = new Map<string, { r: number; c: number; key: string }[]>();
	for (const [a, rule] of Object.entries(dv)) {
		const p = parseAddr(a);
		if (!p) {
			out[a.replace(/^range:/, "")] = rule;
			continue;
		}
		const key = `${p[1]}|${JSON.stringify(rule)}`;
		cols.set(key, [...(cols.get(key) ?? []), { r: p[0], c: p[1], key: a }]);
	}
	for (const list of cols.values()) {
		list.sort((a, b) => a.r - b.r);
		let start = 0;
		for (let i = 1; i <= list.length; i++) {
			if (i < list.length && list[i].r === list[i - 1].r + 1) continue;
			out[rectRef([list[start].r, list[start].c, list[i - 1].r, list[start].c])] = dv[list[start].key];
			start = i;
		}
	}
	return out;
}

/* ---------- xls（旧形式）と、解析に失敗したxlsxの代替 ---------- */

/** xlsのコメントには末尾に制御情報が混ざることがあるため、本文だけを取り出す。 */
function cleanNote(s: string): string {
	const end = s.indexOf("\0");
	return (end < 0 ? s : s.slice(0, end)).replace(/\r\n?/g, "\n").trim();
}

function readLegacy(bytes: Uint8Array, dateStyle: "iso" | "excel"): ReadResult {
	let wb: XLSX.WorkBook;
	try {
		wb = XLSX.read(bytes, { type: "array", cellFormula: true, cellNF: true, cellStyles: true, cellText: false, bookVBA: false });
	} catch (e) {
		const msg = e instanceof Error ? e.message : "";
		throw new Error(/password|encrypt/i.test(msg) ? "パスワードで保護されたファイルは変換できません。" : "Excelファイルを開けません。ファイルが壊れているか、対応していない形式です。");
	}
	const styles = new StyleTable([]);
	const issues: Issue[] = [{ level: "critical", message: "旧形式(.xls)では、フォント・罫線・配置などの書式、画像、グラフを読み取れません。必要な場合はExcelで.xlsxに保存し直してから変換してください。" }];
	const toCell = (x: XLSX.CellObject): Cell => {
		const fmt = typeof x.z === "string" ? x.z : undefined;
		const date = x.t === "n" && isDateFormat(fmt);
		const err = (x as { w?: string }).w ?? XLSX.utils.format_cell(x);
		const t: CellType = x.t === "z" || x.v === undefined ? "z" : x.t === "e" ? "e" : x.t === "b" ? "b" : x.t === "n" ? (date ? "d" : "n") : "s";
		const v = t === "z" ? null : t === "e" ? err : (x.v as string | number | boolean);
		const cell: Cell = { t, v: typeof v === "string" ? v.replace(/\r\n?/g, "\n") : v, text: "" };
		if (cell.v === "" && !x.f) return { t: "z", v: null, text: "" };
		cell.text = displayText(t, cell.v, fmt, dateStyle);
		if (x.f && !hasExternalRef(x.f) && !hasStructuredRef(x.f)) cell.f = x.f;
		if (x.l?.Target) cell.link = x.l.Target;
		if (x.c?.length) cell.note = x.c.map((n) => cleanNote(n.t ?? "")).join("\n");
		const s = fmt && fmt !== "General" ? styles.add({ numFmt: fmt }) : undefined;
		if (s !== undefined) cell.s = s;
		return cell;
	};
	const sheets = wb.SheetNames.map((name, i): SheetModel => {
		const ws = wb.Sheets[name];
		const sheet: SheetModel = {
			name, state: (["visible", "hidden", "veryHidden"] as const)[wb.Workbook?.Sheets?.[i]?.Hidden ?? 0],
			rows: new Map(), merges: [], rowDims: new Map(), colDims: new Map(), images: [], charts: [], shapes: [], extras: {},
		};
		for (const [a, x] of Object.entries(ws)) {
			const p = a[0] === "!" ? null : parseAddr(a);
			if (!p) continue;
			const cell = toCell(x as XLSX.CellObject);
			if (cell.t === "z" && !cell.f && !cell.note) continue;
			if (!sheet.rows.has(p[0])) sheet.rows.set(p[0], new Map());
			sheet.rows.get(p[0])!.set(p[1], cell);
		}
		sheet.rows = new Map([...sheet.rows].sort((a, b) => a[0] - b[0]).map(([r, c]) => [r, new Map([...c].sort((a, b) => a[0] - b[0]))]));
		sheet.merges = (ws["!merges"] ?? []).map((m) => [m.s.r + 1, m.s.c + 1, m.e.r + 1, m.e.c + 1]);
		(ws["!cols"] ?? []).forEach((c, k) => {
			if (c) sheet.colDims.set(k + 1, { ...(c.width ? { w: c.width } : {}), ...(c.hidden ? { hidden: true } : {}) });
		});
		(ws["!rows"] ?? []).forEach((r, k) => {
			if (r && (r.hidden || r.hpt)) sheet.rowDims.set(k + 1, { ...(r.hpt ? { h: r.hpt } : {}), ...(r.hidden ? { hidden: true } : {}) });
		});
		if (ws["!autofilter"]) sheet.extras.autoFilter = ws["!autofilter"].ref;
		return sheet;
	});
	return { model: { sheets, styles: styles.list, images: [], names: [] }, issues };
}

/* ---------- csv ---------- */

export function decodeText(bytes: Uint8Array): { text: string; encoding: string } {
	if (bytes[0] === 0xff && bytes[1] === 0xfe) return { text: new TextDecoder("utf-16le").decode(bytes), encoding: "UTF-16" };
	try {
		return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes), encoding: "UTF-8" };
	} catch {
		return { text: new TextDecoder("shift_jis").decode(bytes), encoding: "Shift_JIS" };
	}
}

export function parseCsv(text: string): string[][] {
	const first = text.split(/\r?\n/, 1)[0];
	const count = (d: string): number => first.split(d).length;
	const delim = [",", "\t", ";"].reduce((a, b) => (count(b) > count(a) ? b : a));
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
		if (ch === '"' && cur === "") {
			quoted = true;
			any = true;
		} else if (ch === delim) {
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

function readCsv(bytes: Uint8Array, baseName: string): ReadResult {
	const { text, encoding } = decodeText(bytes);
	const styles = new StyleTable([]);
	const sheet: SheetModel = {
		name: baseName.replace(/[\\/?*[\]:]/g, "_").slice(0, 31) || "Sheet1", state: "visible",
		rows: new Map(), merges: [], rowDims: new Map(), colDims: new Map(), images: [], charts: [], shapes: [], extras: {},
	};
	parseCsv(text.replace(/^\uFEFF/, "")).forEach((line, i) => {
		const cells = new Map<number, Cell>();
		line.forEach((raw, j) => {
			if (raw === "") return;
			const x = inferValue(raw);
			const cell: Cell = { t: x.t, v: typeof x.v === "string" ? x.v.replace(/\r\n?/g, "\n") : x.v, text: raw.replace(/\r\n?/g, "\n") };
			const s = x.fmt ? styles.add({ numFmt: x.fmt }) : undefined;
			if (s !== undefined) cell.s = s;
			cells.set(j + 1, cell);
		});
		if (cells.size) sheet.rows.set(i + 1, cells);
	});
	const issues: Issue[] = encoding === "UTF-8" ? [] : [{ level: "info", message: `CSVを${encoding}として読み込みました。` }];
	return { model: { sheets: [sheet], styles: styles.list, images: [], names: [] }, issues };
}
