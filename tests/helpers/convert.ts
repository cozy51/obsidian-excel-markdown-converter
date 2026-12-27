import { type ExcelToMdOutput, excelToMarkdown, markdownToExcel } from "../../src/core/engine";
import { readExcel } from "../../src/core/read-excel";
import type { ImageBytes } from "../../src/core/to-workbook";
import { type Cell, DEFAULT_E2M, DEFAULT_M2E, type ExcelToMdOptions, type MdToExcelOptions, type WorkbookModel } from "../../src/core/types";
import { parseAddr } from "../../src/core/a1";

export const NOW = "2026-12-27T00:00:00.000Z";

export function toMd(bytes: Uint8Array, opts: Partial<ExcelToMdOptions> = {}, ext = "xlsx", name = "部品管理表"): Promise<ExcelToMdOutput> {
	return excelToMarkdown(bytes, ext, name, { ...DEFAULT_E2M, ...opts }, NOW);
}

export const imagesOf = (o: ExcelToMdOutput): ImageBytes => new Map(o.images.map((i) => [i.token, { ext: i.ext, bytes: i.bytes }]));

/** Markdownを編集してからExcelへ戻し、書き出したファイルを読み直す。 */
export async function back(o: ExcelToMdOutput, edit: (md: string) => string = (s) => s, opts: Partial<MdToExcelOptions> = {}): Promise<{ model: WorkbookModel; out: Awaited<ReturnType<typeof markdownToExcel>> }> {
	const text = edit(o.files[0].text);
	const out = await markdownToExcel(text, "部品管理表", o.meta, imagesOf(o), { ...DEFAULT_M2E, ...opts });
	return { model: (await readExcel(out.bytes, "xlsx", "x")).model, out };
}

export async function fromMd(text: string, opts: Partial<MdToExcelOptions> = {}, images: ImageBytes = new Map()): Promise<{ model: WorkbookModel; out: Awaited<ReturnType<typeof markdownToExcel>> }> {
	const out = await markdownToExcel(text, "ノート", null, images, { ...DEFAULT_M2E, ...opts });
	return { model: (await readExcel(out.bytes, "xlsx", "x")).model, out };
}

export function cell(m: WorkbookModel, sheet: string, a: string): Cell | undefined {
	const [r, c] = parseAddr(a)!;
	const s = m.sheets.find((x) => x.name === sheet);
	if (!s) throw new Error(`no sheet ${sheet}`);
	return s.rows.get(r)?.get(c);
}

export const styleOf = (m: WorkbookModel, x: Cell | undefined): WorkbookModel["styles"][number] => (x?.s === undefined ? {} : m.styles[x.s]);
