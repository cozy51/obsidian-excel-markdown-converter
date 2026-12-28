import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { addr, parseRect, rectRef } from "./a1";
import { mapFormula } from "./formula";
import type { Cell, Issue, SheetModel, TablePart, WorkbookModel } from "./types";
import { type XmlNode, child } from "./xml";

/** 集計行の関数と、Excelが集計行のセルに入れるSUBTOTALの番号 */
const TOTALS: Record<string, number> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 };
const BUILT_IN = /^TableStyle(Light|Medium|Dark)\d+$/;
const FALLBACK = "TableStyleLight15";

/** テーブルの部品（xl/tables/tableN.xml）を読み取る。 */
export function readTable(t: XmlNode, raw: string): TablePart {
	const text = (s: string): string => s.replace(/_x000a_/gi, "\n");
	const style = child(t, "tableStyleInfo");
	const on = (k: string): boolean => style?.attrs[k] === "1" || style?.attrs[k] === "true";
	// 絞り込み条件は、ほかの部品を参照しない単純なものだけをそのまま保持する
	const filter = /<autoFilter\b[^>]*>([\s\S]*?)<\/autoFilter>/.exec(raw)?.[1] ?? "";
	const formula = (c: XmlNode, name: string): string | undefined => child(c, name)?.text || undefined;
	return {
		name: t.attrs.displayName ?? t.attrs.name ?? "", ref: t.attrs.ref ?? "", header: t.attrs.headerRowCount !== "0", totals: Number(t.attrs.totalsRowCount ?? 0) > 0,
		filter: child(t, "autoFilter") ? (/dxfId|<(?!\/|(filterColumn|filters?|customFilters?)\b)/.test(filter) ? "" : filter) : null,
		columns: (child(t, "tableColumns")?.children ?? []).map((c) => text(c.attrs.name ?? "")),
		details: (child(t, "tableColumns")?.children ?? []).map((c) => ({
			label: c.attrs.totalsRowLabel === undefined ? undefined : text(c.attrs.totalsRowLabel),
			fn: c.attrs.totalsRowFunction,
			total: formula(c, "totalsRowFormula"),
			calc: formula(c, "calculatedColumnFormula"),
		})),
		style: style ? { name: style.attrs.name ?? "", first: on("showFirstColumn"), last: on("showLastColumn"), rows: on("showRowStripes"), cols: on("showColumnStripes") } : null,
	};
}

/** テーブル名[列名] 形式で書ける名前にする。 */
const quote = (name: string): string => name.replace(/[[\]#'@]/g, "'$&");

/** 編集後の見出しにテーブルの列名をそろえ、Excelで開けないテーブルを取り除く。 */
export function settleTables(sheet: SheetModel, where: string, issues: Issue[]): void {
	const out: { t: TablePart; rect: number[] }[] = [];
	for (const t of sheet.extras.tables ?? []) {
		const rect = parseRect(t.ref);
		const drop = (why: string): void => void issues.push({ level: "warn", message: `${where}のテーブル「${t.name}」は、${why}ため通常の表にしました。` });
		if (!rect || rect[2] - rect[0] + 1 <= Number(t.header) + Number(t.totals)) {
			drop("データの行がない");
			continue;
		}
		const hits = (o: number[]): boolean => o[0] <= rect[2] && o[2] >= rect[0] && o[1] <= rect[3] && o[3] >= rect[1];
		if (sheet.merges.some(hits) || out.some((o) => hits(o.rect))) {
			drop("結合したセルまたは別のテーブルと重なる");
			continue;
		}
		out.push({ t, rect });
		if (!t.header) continue;
		// 見出しのセルと列名が違うと、Excelがファイルを破損とみなす
		const used = new Set<string>();
		const renamed: string[] = [];
		const columns = t.columns.map((_, i) => {
			const c = rect[1] + i;
			const x = sheet.rows.get(rect[0])?.get(c);
			const own = x && x.v !== null ? (x.t === "s" ? String(x.v) : x.text || String(x.v)) : "";
			let name = own || `列${i + 1}`;
			for (let n = 2; used.has(name.toLowerCase()); n++) name = `${own || "列"}${n}`;
			used.add(name.toLowerCase());
			if (name !== own) renamed.push(name);
			if (x?.t !== "s" || x.v !== name || x.f) {
				const cell: Cell = { ...x, t: "s", v: name, text: name };
				delete cell.f;
				delete cell.arr;
				if (x?.v !== name) delete cell.runs;
				if (!sheet.rows.has(rect[0])) sheet.rows.set(rect[0], new Map());
				sheet.rows.get(rect[0])!.set(c, cell);
			}
			return name;
		});
		if (renamed.length) issues.push({ level: "warn", message: `${where}のテーブル「${t.name}」では、空欄または重複した見出しに名前を付けました: ${renamed.join("、")}` });
		if (columns.some((n, i) => n !== t.columns[i])) {
			// 古い列名を使う式は残さない（セルの数式は通常の参照として残る）
			t.columns = columns;
			for (const d of t.details) d.calc = d.total = undefined;
		}
	}
	if (out.length) sheet.extras.tables = out.map((o) => o.t);
	else delete sheet.extras.tables;
}

export type Resolve = (f: string, sheet: string, row: number, col: number) => string | null;

/** 計算列と集計行のセルは、Excelの定義と食い違わないようにテーブルの式で書く。戻り値は「シート名!番地」→ 式。 */
export function tableFormulas(model: WorkbookModel, resolve: Resolve): Map<string, string> {
	const out = new Map<string, string>();
	const plain = (f: string): string => mapFormula(f, (r) => ({ ...r, abs: [false, false, false, false] }));
	for (const s of model.sheets) for (const t of s.extras.tables ?? []) {
		const [r1, c1, r2] = parseRect(t.ref)!;
		t.details.forEach((d, i) => {
			const col = c1 + i;
			const at = (row: number, f: string | undefined): boolean => {
				const x = s.rows.get(row)?.get(col);
				const r = f && x?.f && !x.arr ? resolve(f, s.name, row, col) : null;
				if (r === null || plain(r) !== plain(x!.f!)) return false;
				if (f!.includes("[")) out.set(`${s.name}!${addr(row, col)}`, f!);
				return true;
			};
			if (d.calc) {
				let any = false;
				for (let r = r1 + Number(t.header); r <= r2 - Number(t.totals); r++) any = at(r, d.calc) || any;
				if (!any) d.calc = undefined;
			}
			if (!t.totals) return;
			const x = s.rows.get(r2)?.get(col);
			const f = d.fn === "custom" ? d.total : d.fn && TOTALS[d.fn] ? `SUBTOTAL(${TOTALS[d.fn]},${t.name}[${quote(t.columns[i])}])` : undefined;
			if (!at(r2, f)) d.fn = d.total = undefined;
			d.label = !x?.f && x?.t === "s" && x.v !== "" ? String(x.v) : undefined;
		});
	}
	return out;
}

const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/\r?\n/g, "_x000a_");

function tableXml(t: TablePart, id: number, style: string): string {
	const rect = parseRect(t.ref)!;
	const filter = t.filter === null || !t.header ? "" : `<autoFilter ref="${rectRef([rect[0], rect[1], rect[2] - Number(t.totals), rect[3]])}">${t.filter}</autoFilter>`;
	const columns = t.columns.map((name, i) => {
		const d = t.details[i];
		const attrs = `${d.label === undefined ? "" : ` totalsRowLabel="${esc(d.label)}"`}${d.fn ? ` totalsRowFunction="${esc(d.fn)}"` : ""}`;
		return `<tableColumn id="${i + 1}" name="${esc(name)}"${attrs}>${d.calc ? `<calculatedColumnFormula>${esc(d.calc)}</calculatedColumnFormula>` : ""}${d.total ? `<totalsRowFormula>${esc(d.total)}</totalsRowFormula>` : ""}</tableColumn>`;
	});
	const flag = (v: boolean): string => (v ? "1" : "0");
	const look = t.style ? `<tableStyleInfo${style ? ` name="${esc(style)}"` : ""} showFirstColumn="${flag(t.style.first)}" showLastColumn="${flag(t.style.last)}" showRowStripes="${flag(t.style.rows)}" showColumnStripes="${flag(t.style.cols)}"/>` : "";
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${t.ref}"${t.header ? "" : ' headerRowCount="0"'}${t.totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${filter}<tableColumns count="${columns.length}">${columns.join("")}</tableColumns>${look}</table>`;
}

/** ExcelJSは計算列や集計行の式、フィルターなしのテーブルを書けないため、書き出したファイルの部品を置き換える。 */
export function replaceTables(bytes: Uint8Array, model: WorkbookModel, issues: Issue[]): Uint8Array {
	const tables = model.sheets.flatMap((s) => s.extras.tables ?? []);
	if (!tables.length) return bytes;
	const files = unzipSync(bytes);
	const custom: string[] = [];
	tables.forEach((t, i) => {
		const path = `xl/tables/table${i + 1}.xml`;
		if (!files[path] || !strFromU8(files[path]).includes(` ref="${t.ref}"`)) throw new Error(`テーブル「${t.name}」を書き込めませんでした。`);
		const own = t.style?.name ?? "";
		if (own && !BUILT_IN.test(own)) custom.push(t.name);
		files[path] = strToU8(tableXml(t, i + 1, own && !BUILT_IN.test(own) ? FALLBACK : own));
	});
	if (custom.length) issues.push({ level: "warn", message: `独自に作成したテーブルスタイルは復元できないため、標準のスタイルにしました: ${custom.join("、")}` });
	return zipSync(files);
}
