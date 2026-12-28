import ExcelJS from "exceljs";
import { addr, rectRef } from "./a1";
import { resolveStructured } from "./read-excel";
import { replaceTables, tableFormulas } from "./tables";
import type { Cell, Issue, SheetModel, WorkbookModel } from "./types";

function cellValue(x: Cell, formula = x.f): ExcelJS.CellValue {
	const plain = (): string | number | boolean | ExcelJS.CellErrorValue | null => (x.t === "e" ? ({ error: x.v } as ExcelJS.CellErrorValue) : x.v);
	if (formula) {
		const v: Record<string, unknown> = { formula };
		if (x.v !== null) v.result = plain();
		if (x.arr) Object.assign(v, { shareType: "array", ref: x.arr });
		return v as unknown as ExcelJS.CellFormulaValue;
	}
	const rich = x.runs && x.t === "s" ? { richText: x.runs.map((r) => ({ text: r.text, ...(r.font ? { font: r.font } : {}) })) } : null;
	if (x.link) return { text: rich ?? String(x.v ?? x.link), hyperlink: x.link, ...(x.tip ? { tooltip: x.tip } : {}) } as unknown as ExcelJS.CellHyperlinkValue;
	return rich ? (rich) : plain();
}

export async function writeExcel(model: WorkbookModel, issues: Issue[]): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	wb.creator = "Excel Markdown Converter";
	// Markdownで値が編集されていても、Excelで開いたときに必ず再計算させる
	wb.calcProperties.fullCalcOnLoad = true;
	if (model.theme) (wb as unknown as { _themes: Record<string, string> })._themes = { theme1: model.theme };
	const tables = new Map(model.sheets.flatMap((s) => (s.extras.tables ?? []).map((t) => [t.name.toLowerCase(), { ...t, sheet: s.name }] as const)));
	const formulas = tableFormulas(model, (f, sheet, row, col) => resolveStructured(f, tables, sheet, row, col));
	const imageIds = model.images.map((i) => wb.addImage({ buffer: i.bytes as unknown as ExcelJS.Buffer, extension: i.ext as "png" | "jpeg" | "gif" }));
	for (const s of model.sheets) writeSheet(wb, s, model, imageIds, formulas, issues);
	for (const n of model.names) for (const r of n.ranges) {
		try {
			wb.definedNames.add(r, n.name);
		} catch {
			issues.push({ level: "warn", message: `名前の定義「${n.name}」を復元できませんでした。` });
		}
	}
	const visible = model.sheets.findIndex((s) => s.state === "visible");
	wb.views = [{ x: 0, y: 0, width: 24000, height: 14000, firstSheet: 0, activeTab: Math.max(0, visible), visibility: "visible" }];
	return replaceTables(new Uint8Array(await wb.xlsx.writeBuffer()), model, issues);
}

function writeSheet(wb: ExcelJS.Workbook, s: SheetModel, model: WorkbookModel, imageIds: number[], formulas: Map<string, string>, issues: Issue[]): void {
	const x = s.extras;
	const ws = wb.addWorksheet(s.name, {
		state: s.state,
		...(x.views ? { views: x.views as ExcelJS.WorksheetView[] } : {}),
		...(x.pageSetup ? { pageSetup: x.pageSetup } : {}),
		...(x.headerFooter ? { headerFooter: x.headerFooter } : {}),
	});
	if (x.tabColor) ws.properties.tabColor = x.tabColor;
	if (x.defaultRowHeight) ws.properties.defaultRowHeight = x.defaultRowHeight;
	if (x.defaultColWidth) ws.properties.defaultColWidth = x.defaultColWidth;
	for (const [c, d] of s.colDims) {
		const col = ws.getColumn(c);
		if (d.w !== undefined) col.width = d.w;
		if (d.hidden) col.hidden = true;
		if (d.s !== undefined) (col as unknown as { style: unknown }).style = model.styles[d.s];
	}
	for (const [r, d] of s.rowDims) {
		const row = ws.getRow(r);
		if (d.s !== undefined) (row as unknown as { style: unknown }).style = { ...model.styles[d.s] };
		if (d.h !== undefined) row.height = d.h;
		if (d.hidden) row.hidden = true;
	}
	for (const [r, cells] of [...s.rows].sort((a, b) => a[0] - b[0])) {
		const row = ws.getRow(r);
		for (const [c, cell] of cells) {
			const xc = row.getCell(c);
			xc.style = cell.s === undefined ? {} : { ...model.styles[cell.s] };
			const v = cellValue(cell, formulas.get(`${s.name}!${addr(r, c)}`));
			if (v !== null) xc.value = v;
			if (cell.note) xc.note = cell.note;
		}
	}
	for (const m of s.merges) {
		try {
			ws.mergeCellsWithoutStyle(rectRef(m));
		} catch {
			issues.push({ level: "warn", message: `シート「${s.name}」のセル結合 ${rectRef(m)} を設定できませんでした。` });
		}
	}
	if (x.autoFilter) ws.autoFilter = x.autoFilter;
	for (const t of x.tables ?? []) {
		// addTable はセルの値を上書きするため、部品の登録だけを行う（中身は replaceTables で書く）
		const model = { name: t.name, tableRef: t.ref, autoFilterRef: t.ref, headerRow: t.header, totalsRow: t.totals, columns: t.columns.map((name) => ({ name })), style: {} };
		(ws as unknown as { tables: Record<string, unknown> }).tables[t.name] = { model };
	}
	for (const cf of x.conditional ?? []) ws.addConditionalFormatting(cf as unknown as ExcelJS.ConditionalFormattingOptions);
	const dv = (ws as unknown as { dataValidations: { add: (a: string, v: unknown) => void } }).dataValidations;
	for (const [a, v] of Object.entries(x.validations ?? {})) dv.add(a, v);
	for (const p of s.images) {
		const at = (a: typeof p.from): Record<string, number> => ({ nativeCol: a.col, nativeColOff: a.colOff, nativeRow: a.row, nativeRowOff: a.rowOff });
		ws.addImage(imageIds[p.image], (p.to ? { tl: at(p.from), br: at(p.to), editAs: "oneCell" } : { tl: at(p.from), ext: p.ext ?? { width: 320, height: 240 } }) as unknown as ExcelJS.ImagePosition);
	}
}
