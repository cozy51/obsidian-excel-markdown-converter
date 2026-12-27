/** 変換コアの入口。Web Workerと自動テストの両方から呼び出す（Obsidianに依存しない）。 */
import { parseMarkdown, summarize, type MdSummary } from "./md-parse";
import { parseMetadata, serializeMetadata } from "./metadata";
import { readExcel } from "./read-excel";
import { computeBlocks, templateStart } from "./blocks";
import { imageToken } from "./tokens";
import { type MarkdownFile, toMarkdown } from "./to-markdown";
import { type ImageBytes, toWorkbook } from "./to-workbook";
import { DEFAULT_E2M, LARGE_CELLS, lightPlan } from "./types";
import type { ConversionStats, ExcelToMdOptions, FidelityItem, ImageData, Issue, MdToExcelOptions, SheetModel, SheetSummary, WorkbookModel } from "./types";
import { compareWorkbooks } from "./verify";
import { writeExcel } from "./write-excel";

export interface ExcelInspection {
	sheets: SheetSummary[];
	issues: Issue[];
}

export interface ExcelToMdOutput {
	files: MarkdownFile[];
	/** 補助メタデータ（JSON）。保存しない設定では null */
	meta: string | null;
	images: { token: string; ext: string; bytes: Uint8Array; sheet: string; seq: number }[];
	stats: ConversionStats;
	issues: Issue[];
	fidelity: FidelityItem[];
	headings: string[];
}

export interface MdToExcelOutput {
	bytes: Uint8Array;
	stats: ConversionStats;
	issues: Issue[];
	fidelity: FidelityItem[];
	metaApplied: boolean;
}

function summary(model: WorkbookModel, opts: ExcelToMdOptions): SheetSummary[] {
	return model.sheets.map((s) => {
		let rows = 0;
		let formulas = 0;
		const cols = new Set<number>();
		for (const cells of s.rows.values()) {
			let any = false;
			for (const [c, x] of cells) {
				if (x.f) formulas++;
				if (x.v === null && !x.f) continue;
				any = true;
				cols.add(c);
			}
			if (any) rows++;
		}
		return { name: s.name, hidden: s.state !== "visible", rows, cols: cols.size, images: s.images.length, formulas, ...tableCells(s, opts) };
	});
}

export async function inspectExcel(bytes: Uint8Array, ext: string, baseName: string, opts: ExcelToMdOptions = DEFAULT_E2M): Promise<ExcelInspection> {
	const { model, issues } = await readExcel(bytes, ext, baseName);
	for (const s of model.sheets) {
		if (s.charts.length) issues.push({ level: "critical", message: `シート「${s.name}」のグラフ ${s.charts.length} 件は、参照情報のみの記録になります。` });
		if (s.shapes.length) issues.push({ level: "critical", message: `シート「${s.name}」の図形 ${s.shapes.length} 件は、文字のみの記録になります。` });
	}
	return { sheets: summary(model, opts), issues };
}

export async function excelToMarkdown(bytes: Uint8Array, ext: string, baseName: string, opts: ExcelToMdOptions, now: string): Promise<ExcelToMdOutput> {
	const { model, issues } = await readExcel(bytes, ext, baseName, opts.dateStyle);
	const source = { name: baseName, ext, size: bytes.length };
	opts = lighten(model, opts, issues);
	const r = toMarkdown(model, baseName, source, opts, now);
	issues.push(...r.issues);
	if (!opts.keepFormulas && r.stats.formulas) issues.push({ level: "critical", message: `数式 ${r.stats.formulas} 件は、設定により計算結果の値のみを出力しました。` });
	if (r.files.length > 1) issues.push({ level: "critical", message: "シートごとに分割したため、1つのExcelファイルにまとめて戻すことはできません（シートごとのExcelには戻せますが、ほかのシートを参照する数式は値になります）。" });
	const meta = opts.saveMeta ? serializeMetadata(r.meta) : null;
	if (!meta) issues.push({ level: "critical", message: "補助メタデータを保存しないため、書式・数式・配置などのExcel固有の情報は失われます。" });

	const images = r.usedImages.map((u) => ({ token: imageToken(u.image, model.images[u.image].ext), ext: model.images[u.image].ext, bytes: model.images[u.image].bytes, sheet: u.sheet, seq: u.seq }));
	const bytesOf: ImageBytes = new Map(images.map((i): [string, ImageData] => [i.token, { ext: i.ext, bytes: i.bytes }]));
	// 生成したMarkdownだけを読み直してExcelの内容へ戻し、元と比較する
	const back: WorkbookModel = { sheets: [], styles: [], images: [], names: [] };
	const fidelity: FidelityItem[] = [];
	for (const f of r.files) {
		const b = toWorkbook(parseMarkdown(f.text), baseName, meta ? parseMetadata(meta) : null, bytesOf, { ...VERIFY_OPTIONS, restoreFormats: meta !== null });
		if (r.files.length === 1) {
			fidelity.push(...compareWorkbooks({ ...model, sheets: model.sheets.filter((s) => !opts.sheets || opts.sheets.includes(s.name)) }, b.model));
		} else back.sheets.push(...b.model.sheets);
		if (r.files.length > 1) merge(fidelity, compareWorkbooks(model, b.model, [f.sheet!]));
	}
	const lost = fidelity.filter((x) => VALUE_LABELS.has(x.label) && x.kept < x.total);
	if (meta) for (const x of lost) issues.push({ level: "critical", message: `検証: ${x.label} ${x.total - x.kept} 件が元のExcelと一致しません（例: ${x.samples[0]}）` });
	return { files: r.files, meta, images, stats: r.stats, issues, fidelity, headings: r.headings };
}

function tableCells(sheet: SheetModel, opts: ExcelToMdOptions): { cells: number; lightCells: number } {
	const count = (omitTemplateRows: boolean): number => computeBlocks(sheet, { ...opts, omitTemplateRows }).reduce((n, b) => n + (b.kind === "table" ? b.rows.length * b.cols.length : 0), 0);
	return { cells: count(false), lightCells: count(true) };
}

/** 表が大きすぎてObsidianで開けないノートになるのを防ぐ。 */
function lighten(model: WorkbookModel, opts: ExcelToMdOptions, issues: Issue[]): ExcelToMdOptions {
	const sheets = model.sheets.filter((s) => (!opts.sheets || opts.sheets.includes(s.name)) && (s.state === "visible" || opts.includeHiddenSheets));
	const show = (n: number): string => n.toLocaleString("en-US");
	const sizes = sheets.map((s) => ({ name: s.name, ...tableCells(s, opts) }));
	const before = sizes.reduce((n, s) => n + s.cells, 0);
	const { light, split } = lightPlan(sizes, opts.lightenLarge);
	if (light) {
		opts = { ...opts, mode: "readable", omitTemplateRows: true, layout: split ? "split" : opts.layout };
		const kept = opts.saveMeta ? "色と数式は補助メタデータに保存しています。" : "";
		issues.push({ level: "info", message: `表が大きいため（合計 ${show(before)} セル）、${split ? "シートごとにファイルを分割し、" : ""}色と数式のタグを省いて軽くしました。${kept}` });
		const omitted = sheets.filter((s) => templateStart(s) !== null);
		if (omitted.length) issues.push({ level: opts.saveMeta ? "info" : "critical", message: `入力待ちのひな形の行（連番や、上の行と同じ結果の数式だけの行）を本文から省きました${opts.saveMeta ? "。補助メタデータに保存し、Excelへ戻すときに復元します" : ""}: ${omitted.map((s) => `${s.name}（${templateStart(s)}行目以降）`).join("、")}` });
	}
	const big = sizes.map((s) => ({ name: s.name, cells: light ? s.lightCells : s.cells })).filter((s) => s.cells > LARGE_CELLS);
	if (big.length) issues.push({ level: "warn", message: `表が大きいため、開くと重くなる可能性があります: ${big.map((s) => `${s.name}（${show(s.cells)} セル）`).join("、")}` });
	return opts;
}

const VALUE_LABELS = new Set(["値", "文字列", "数値", "日付・時刻", "論理値", "エラー値", "数式の計算結果", "シート名・並び順"]);
const VERIFY_OPTIONS: MdToExcelOptions = {
	sheetMode: "heading", tables: null, includeText: true, autoWidth: false, autoHeight: false, emphasizeHeader: false, borders: false,
	freezeHeader: false, autoFilter: false, restoreImages: true, restoreFormats: true,
};

function merge(into: FidelityItem[], add: FidelityItem[]): void {
	for (const a of add) {
		const hit = into.find((x) => x.label === a.label);
		if (hit) {
			hit.total += a.total;
			hit.kept += a.kept;
			hit.samples = [...hit.samples, ...a.samples].slice(0, 5);
		} else into.push({ ...a });
	}
}

export function inspectMarkdown(text: string): MdSummary {
	return summarize(parseMarkdown(text));
}

export async function markdownToExcel(text: string, baseName: string, metaText: string | null, images: ImageBytes, opts: MdToExcelOptions): Promise<MdToExcelOutput> {
	const doc = parseMarkdown(text);
	const issues: Issue[] = [];
	let meta = null;
	if (metaText !== null && opts.restoreFormats) {
		try {
			meta = parseMetadata(metaText);
		} catch (e) {
			issues.push({ level: "critical", message: `${e instanceof Error ? e.message : String(e)} 書式などは復元せずに変換しました。` });
		}
	}
	const r = toWorkbook(doc, baseName, meta, images, opts);
	issues.push(...r.issues);
	const skipped = opts.tables === null ? [] : doc.tables.filter((t) => !opts.tables!.includes(t.index));
	if (skipped.length) issues.push({ level: "critical", message: `選択していない表 ${skipped.length} 件と、その見出しの本文は、Excelに含まれません: ${[...new Set(skipped.map((t) => t.heading || "見出しなし"))].join("、")}` });
	if (summarize(doc).hasFrontmatter) issues.push({ level: "critical", message: "ノートのプロパティはExcelに出力されません。" });
	const bytes = await writeExcel(r.model, issues);
	// 書き出したファイルを読み直し、意図した内容になっているか確認する
	const check = await readExcel(bytes, "xlsx", baseName);
	const fidelity = compareWorkbooks(r.model, check.model);
	for (const x of fidelity) if (VALUE_LABELS.has(x.label) && x.kept < x.total) issues.push({ level: "critical", message: `検証: ${x.label} ${x.total - x.kept} 件が書き出し後に一致しません（例: ${x.samples[0]}）` });
	return { bytes, stats: r.stats, issues, fidelity, metaApplied: r.metaApplied };
}

/** 行データをノートに変換する独立機能のための読み取り。 */
export async function readRows(bytes: Uint8Array, ext: string, baseName: string, sheetName: string): Promise<{ header: string[]; rows: { t: string; v: string | number | boolean | null; text: string }[][] }> {
	const { model } = await readExcel(bytes, ext, baseName);
	const sheet = model.sheets.find((s) => s.name === sheetName);
	if (!sheet) throw new Error(`シート「${sheetName}」が見つかりません。`);
	const filled = [...sheet.rows].map(([, cells]) => new Map([...cells].filter(([, x]) => x.v !== null))).filter((m) => m.size > 0);
	const start = filled.findIndex((m) => m.size > 1);
	const head = filled[Math.max(0, start)];
	if (!head) return { header: [], rows: [] };
	// 見出しが空欄でもデータのある列は残し、列名は画面側で補う
	const cols = [...new Set(filled.slice(Math.max(0, start)).flatMap((m) => [...m.keys()]))].sort((a, b) => a - b);
	return {
		header: cols.map((c) => (head.get(c)?.text ?? "").replace(/\s+/g, " ").trim()),
		rows: filled.slice(Math.max(0, start) + 1).map((m) => cols.map((c) => {
			const x = m.get(c);
			return x ? { t: x.t, v: x.v, text: x.text } : { t: "z", v: null, text: "" };
		})),
	};
}
