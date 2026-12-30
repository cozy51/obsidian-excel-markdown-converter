import { addr, parseRect, rectRef } from "./a1";
import { alignTables } from "./align";
import { range } from "./blocks";
import { type Ref, fromPowerTables, mapFormula } from "./formula";
import { decodeUrl, parseInline, parsePtb, toArgb } from "./inline";
import { settleTables } from "./tables";
import type { MdBlock, MdDoc, MdTable, MdText } from "./md-parse";
import type { BlockMeta, Metadata, SheetMeta } from "./metadata";
import { SheetNamer } from "./sheet-name";
import { linkUrl, normalize } from "./md-table";
import { cellColors } from "./to-markdown";
import type { Cell, ConversionStats, ImageData, ImagePlacement, Issue, MdToExcelOptions, Rect, SheetModel, StyleJson, TablePart, WorkbookModel } from "./types";
import { inferValue } from "./infer";
import { displayText, hash } from "./values";

const BLANK = hash("");

/** 行・列の追加や削除に合わせて、元の座標を新しい座標へ移す対応表 */
interface SheetMap {
	name: string;
	identity: boolean;
	maxRow: number;
	row: (r: number) => number | null;
	col: (r: number, c: number) => number | null;
}

class Styles {
	private readonly index = new Map<string, number>();
	constructor(readonly list: StyleJson[]) {
		list.forEach((s, i) => this.index.set(JSON.stringify(s), i));
	}
	add(s: StyleJson): number | undefined {
		const key = JSON.stringify(s);
		if (key === "{}") return undefined;
		let at = this.index.get(key);
		if (at === undefined) {
			at = this.list.push(s) - 1;
			this.index.set(key, at);
		}
		return at;
	}
	with(base: number | undefined, patch: StyleJson): number | undefined {
		const b = base === undefined ? {} : this.list[base];
		return this.add({ ...b, ...patch, ...(patch.font ? { font: { ...b.font, ...patch.font } } : {}) });
	}
}

export interface ToWorkbookResult {
	model: WorkbookModel;
	issues: Issue[];
	stats: ConversionStats;
	metaApplied: boolean;
}

export type ImageBytes = Map<string, ImageData>;

interface Ctx {
	opts: MdToExcelOptions;
	styles: Styles;
	images: ImageBytes;
	outImages: ImageData[];
	imageIndex: Map<string, number>;
	issues: Issue[];
	count: { overwritten: number; badFormula: number; lostText: number; wiki: number; missingImages: Set<string>; formulaLost: number };
	/** 元の座標のまま復元した数式（全シートの対応表が揃ってから参照を更新する） */
	pending: { cell: Cell; sheet: string; row: number }[];
}

export function toWorkbook(doc: MdDoc, baseName: string, meta: Metadata | null, images: ImageBytes, opts: MdToExcelOptions): ToWorkbookResult {
	const useMeta = meta !== null && opts.restoreFormats && opts.sheetMode === "heading";
	const ctx: Ctx = {
		opts,
		styles: new Styles(useMeta ? structuredClone(meta.styles) : []),
		images,
		outImages: [],
		imageIndex: new Map(),
		issues: [],
		count: { overwritten: 0, badFormula: 0, lostText: 0, wiki: 0, missingImages: new Set(), formulaLost: 0 },
		pending: [],
	};
	if (meta && !useMeta && opts.restoreFormats) ctx.issues.push({ level: "warn", message: "「見出しごとにシートを作成」以外の方式では、補助メタデータによる復元は行いません。" });

	const wanted = (b: MdBlock): boolean => b.kind === "text" || opts.tables === null || opts.tables.includes(b.index);
	const sections = doc.sections.map((s) => ({ name: s.name, blocks: s.blocks.filter(wanted) }));
	const namer = new SheetNamer();
	const sheets: SheetModel[] = [];
	const maps = new Map<string, SheetMap>();

	if (opts.sheetMode === "heading") {
		const live = sections.filter((s) => s.blocks.length > 0 || s.name !== null).filter((s) => opts.tables === null || s.blocks.some((b) => b.kind === "table"));
		const pairs = new Map<number, number>();
		if (useMeta) {
			const free = new Set(meta.sheets.flatMap((s, i) => (s.emitted ? [i] : [])));
			live.forEach((s, i) => {
				const at = [...free].find((k) => meta.sheets[k].model.name.trim() === s.name);
				if (at === undefined) return;
				pairs.set(i, at);
				free.delete(at);
			});
			// 見出し名が変更された場合は、残ったシートを順番で対応付ける
			const rest = live.map((_, i) => i).filter((i) => !pairs.has(i) && live[i].name !== null);
			if (rest.length === free.size) rest.forEach((i, k) => pairs.set(i, [...free][k]));
			const missing = [...free].filter((k) => ![...pairs.values()].includes(k));
			if (missing.length && meta.options.layout === "single" && opts.tables === null) ctx.issues.push({ level: "warn", message: `Markdownに見出しがないシートは出力しません: ${missing.map((k) => meta.sheets[k].model.name).join("、")}` });
		}
		const built: { order: number; sheet: SheetModel }[] = [];
		let order = -1;
		const queue: { order: number; make: () => SheetModel }[] = [];
		live.forEach((s, i) => {
			const at = pairs.get(i);
			order = at ?? order + 0.001;
			const old = at === undefined ? null : meta!.sheets[at];
			const hasContent = s.blocks.some((b) => b.kind === "table" || opts.includeText || b.images.length > 0);
			if (!old && !hasContent) {
				ctx.count.lostText += s.blocks.length;
				return;
			}
			queue.push({
				order,
				make: () => {
					const name = namer.name(old && s.name === old.model.name.trim() ? old.model.name : (s.name ?? doc.title ?? baseName));
					if (!old) return buildPlain(name, s.blocks, ctx);
					const r = buildFromMeta(name, s.blocks, old, meta!, ctx);
					maps.set(old.model.name.toLowerCase(), r.map);
					return r.sheet;
				},
			});
		});
		if (useMeta && meta.options.layout === "single" && opts.tables === null) {
			meta.sheets.forEach((s, i) => {
				if (s.emitted) return;
				queue.push({
					order: i,
					make: () => {
						const name = namer.name(s.model.name);
						const r = buildFromMeta(name, null, s, meta, ctx);
						maps.set(s.model.name.toLowerCase(), r.map);
						ctx.issues.push({ level: "info", message: `本文に出力していなかった非表示シート「${name}」を補助メタデータから復元しました。` });
						return r.sheet;
					},
				});
			});
		}
		queue.sort((a, b) => a.order - b.order);
		for (const q of queue) built.push({ order: q.order, sheet: q.make() });
		sheets.push(...built.map((b) => b.sheet));
	} else if (opts.sheetMode === "table") {
		for (const s of sections) {
			let text: MdBlock[] = [];
			for (const b of s.blocks) {
				if (b.kind === "text") {
					text.push(b);
					continue;
				}
				sheets.push(buildPlain(namer.name(b.heading || baseName), [...text, b], ctx));
				text = [];
			}
			if (text.length) {
				const last = sheets[sheets.length - 1];
				if (last && opts.includeText) appendText(last, text, ctx);
				else ctx.count.lostText += text.length;
			}
		}
	} else {
		const blocks = sections.flatMap((s): MdBlock[] => [
			...(s.name !== null ? [{ kind: "text" as const, raw: s.name, lines: [{ text: s.name, heading: 2 }], full: s.name, images: [], wiki: 0, code: false }] : []),
			...s.blocks,
		]);
		if (blocks.length) sheets.push(buildPlain(namer.name(doc.title ?? baseName), blocks, ctx));
	}
	if (!sheets.length || !sheets.some((s) => s.rows.size || s.images.length || useMeta)) throw new Error("Excelに変換できる表がありません。");
	if (!sheets.some((s) => s.state === "visible")) sheets[0].state = "visible";

	const names = useMeta ? relocate(ctx, maps, sheets, meta) : [];
	for (const n of namer.changed) if (n.from.trim() !== n.to) ctx.issues.push({ level: "warn", message: `シート名「${n.from}」はExcelの制限に合わせて「${n.to}」に変更しました。` });
	const c = ctx.count;
	if (c.overwritten) ctx.issues.push({ level: "warn", message: `Markdownで値が編集された数式セル ${c.overwritten} 件は、数式ではなく編集後の値にしました。` });
	if (c.badFormula) ctx.issues.push({ level: "warn", message: `Excelの数式に変換できない数式 ${c.badFormula} 件は、表示されている値にしました。` });
	if (c.formulaLost) ctx.issues.push({ level: "warn", message: `参照先のシートが出力対象にない数式 ${c.formulaLost} 件は、計算結果の値にしました。` });
	if (c.lostText) ctx.issues.push({ level: "critical", message: `表以外の本文 ${c.lostText} 箇所は、設定によりExcelに出力していません。` });
	if (c.wiki) ctx.issues.push({ level: "warn", message: `Obsidianの内部リンク ${c.wiki} 件は、表示文字列のみを出力しました。` });
	if (c.missingImages.size) ctx.issues.push({ level: "critical", message: `画像が見つからないか、Excelに挿入できない形式です: ${[...c.missingImages].join("、")}` });

	const stats: ConversionStats = { sheets: sheets.length, tables: 0, rows: 0, cols: 0, images: 0, formulas: 0 };
	for (const s of sheets) {
		stats.rows += s.rows.size;
		stats.images += s.images.length;
		for (const cells of s.rows.values()) {
			for (const [k, x] of cells) {
				if (x.v !== null && x.v !== "") stats.cols = Math.max(stats.cols, k);
				if (x.f) stats.formulas++;
			}
		}
	}
	stats.tables = sections.reduce((n, s) => n + s.blocks.filter((b) => b.kind === "table").length, 0);
	return { model: { sheets, styles: ctx.styles.list, images: ctx.outImages, names, ...(useMeta && meta.theme ? { theme: meta.theme } : {}) }, issues: ctx.issues, stats, metaApplied: useMeta };
}

/* ---------- セルの生成 ---------- */

function emptySheet(name: string): SheetModel {
	return { name, state: "visible", rows: new Map(), merges: [], rowDims: new Map(), colDims: new Map(), images: [], charts: [], shapes: [], extras: {} };
}

function put(sheet: SheetModel, r: number, c: number, cell: Cell): void {
	let row = sheet.rows.get(r);
	if (!row) sheet.rows.set(r, (row = new Map<number, Cell>()));
	row.set(c, cell);
}

type Parsed = ReturnType<typeof parsePtb> & { inline: ReturnType<typeof parseInline>; text: string };

function parseCell(raw: string): Parsed {
	const ptb = parsePtb(raw);
	const inline = parseInline(ptb.inner);
	return { ...ptb, inline, text: normalize(inline.text) };
}

/** 補助メタデータに頼らず、Markdownのセルの内容だけから値を作る。 */
function freshCell(p: Parsed, ctx: Ctx, asText: boolean): Cell {
	const inl = p.inline;
	ctx.count.wiki += inl.wikiLinks;
	const cell: Cell = { t: "z", v: null, text: "" };
	let text = p.text;
	const style: StyleJson = {};
	if (inl.links.length === 1) cell.link = inl.links[0].url;
	else if (inl.links.length > 1) {
		// Excelのセルにはリンクを1つしか設定できないため、URLを文字として残す
		for (const l of inl.links) if (l.text !== l.url) text = text.replace(l.text, () => `${l.text} (${l.url})`);
	}
	if (text !== "") {
		const x = asText || cell.link ? { t: "s" as const, v: text } : inferValue(text);
		cell.t = x.t;
		cell.v = x.v;
		if ("fmt" in x && x.fmt) style.numFmt = x.fmt;
		cell.text = text;
		if (inl.runs && cell.t === "s" && inl.links.length < 2) cell.runs = inl.runs;
		if (Object.keys(inl.font).length) style.font = { ...inl.font };
	}
	const bg = toArgb(p.bg);
	const fg = toArgb(p.fg);
	if (bg) style.fill = { type: "pattern", pattern: "solid", fgColor: { argb: bg } };
	if (fg) style.font = { ...style.font, color: { argb: fg } };
	const s = ctx.styles.add(style);
	if (s !== undefined) cell.s = s;
	return cell;
}

function setFormula(cell: Cell, src: string, rows: number[], cols: number[], self: [number, number], ctx: Ctx): void {
	const f = fromPowerTables(src, rows, cols, self);
	if (f) cell.f = f;
	else ctx.count.badFormula++;
}

/* ---------- 補助メタデータなしの出力 ---------- */

const THIN = { style: "thin" as const, color: { argb: "FFBFBFBF" } };
const HEADER_FILL: StyleJson["fill"] = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E2F3" } };

function buildPlain(name: string, blocks: MdBlock[], ctx: Ctx): SheetModel {
	const sheet = emptySheet(name);
	let row = 1;
	const tables: { first: number; last: number; cols: number }[] = [];
	for (const [i, b] of blocks.entries()) {
		if (b.kind === "text") {
			row = writeText(sheet, b, row, ctx);
			continue;
		}
		if (i > 0 && blocks[i - 1].kind === "table") row++;
		const width = b.rows[0].length;
		writeTable(sheet, b, row, ctx);
		tables.push({ first: row, last: row + b.rows.length - 1, cols: width });
		row += b.rows.length;
	}
	fitSheet(sheet, tables.map((t) => [t.first, 1, t.last, t.cols]), ctx);
	if (tables.length) {
		const t = tables[0];
		if (ctx.opts.freezeHeader && tables.length === 1) sheet.extras.views = [{ state: "frozen", xSplit: 0, ySplit: t.first, topLeftCell: addr(t.first + 1, 1), activeCell: "A1" }];
		// オートフィルターはシートに1つしか設定できない
		if (ctx.opts.autoFilter && tables.length === 1 && t.last > t.first) sheet.extras.autoFilter = rectRef([t.first, 1, t.last, t.cols]);
	}
	return sheet;
}

function writeTable(sheet: SheetModel, b: MdTable, top: number, ctx: Ctx, left = 1): void {
	const rows = b.rows.map((_, i) => top + i);
	const cols = b.rows[0].map((_, j) => left + j);
	b.rows.forEach((line, i) =>
		line.forEach((raw, j) => {
			const p = parseCell(raw);
			const cell = freshCell(p, ctx, i === 0);
			if (p.formula) setFormula(cell, p.formula, rows, cols, [rows[i], cols[j]], ctx);
			const patch: StyleJson = {};
			if (i === 0 && ctx.opts.emphasizeHeader) {
				patch.font = { bold: true };
				if (!p.bg) patch.fill = HEADER_FILL;
			}
			if (ctx.opts.borders) patch.border = { top: THIN, left: THIN, bottom: THIN, right: THIN };
			const align = b.align[j];
			patch.alignment = { vertical: "middle", wrapText: true, ...(align ? { horizontal: align } : {}) };
			const s = ctx.styles.with(cell.s, patch);
			if (s !== undefined) cell.s = s;
			put(sheet, rows[i], cols[j], cell);
			for (const img of p.inline.images) placeImage(sheet, img, rows[i] - 1, cols[j] - 1, ctx, true);
		})
	);
}

function writeText(sheet: SheetModel, b: MdText, row: number, ctx: Ctx): number {
	if (!ctx.opts.includeText) {
		if (b.lines.length) ctx.count.lostText++;
	} else {
		ctx.count.wiki += b.wiki;
		for (const l of b.lines) {
			const cell: Cell = { t: "s", v: l.text, text: l.text };
			const s = l.heading ? ctx.styles.add({ font: { bold: true, size: Math.max(11, 16 - l.heading) } }) : undefined;
			if (s !== undefined) cell.s = s;
			put(sheet, row++, 1, cell);
		}
	}
	for (const img of b.images) row = placeImage(sheet, img, row - 1, 0, ctx, false) + 1;
	return row;
}

function appendText(sheet: SheetModel, blocks: MdBlock[], ctx: Ctx): void {
	let row = Math.max(0, ...sheet.rows.keys()) + 2;
	for (const b of blocks) if (b.kind === "text") row = writeText(sheet, b, row, ctx);
}

/** 画像を配置し、画像の下端の行番号（1始まり）を返す。 */
function placeImage(sheet: SheetModel, link: string, row0: number, col0: number, ctx: Ctx, inCell: boolean): number {
	if (!ctx.opts.restoreImages) return row0;
	const image = imageIndex(link, ctx);
	if (image === null) return row0;
	const size = imageSize(ctx.outImages[image].bytes) ?? { width: 320, height: 240 };
	const scale = Math.min(1, (inCell ? 160 : 640) / size.width);
	const ext = { width: Math.round(size.width * scale), height: Math.round(size.height * scale) };
	sheet.images.push({ image, name: "", from: { row: row0, col: col0, rowOff: 0, colOff: 0 }, ext });
	if (inCell) {
		const d = sheet.rowDims.get(row0 + 1) ?? {};
		sheet.rowDims.set(row0 + 1, { ...d, h: Math.min(409, Math.max(d.h ?? 0, ext.height * 0.75 + 4)) });
		return row0 + 1;
	}
	return row0 + Math.ceil(ext.height / 20) + 1;
}

const INSERTABLE = new Set(["png", "jpeg", "gif"]);

function imageIndex(link: string, ctx: Ctx): number | null {
	const known = ctx.imageIndex.get(link);
	if (known !== undefined) return known;
	const data = ctx.images.get(link);
	if (!data || !INSERTABLE.has(data.ext)) {
		ctx.count.missingImages.add(link);
		return null;
	}
	const at = ctx.outImages.push(data) - 1;
	ctx.imageIndex.set(link, at);
	return at;
}

export function imageSize(b: Uint8Array): { width: number; height: number } | null {
	const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
	if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50) return { width: v.getUint32(16), height: v.getUint32(20) };
	if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49) return { width: v.getUint16(6, true), height: v.getUint16(8, true) };
	if (b[0] !== 0xff || b[1] !== 0xd8) return null;
	for (let i = 2; i + 9 < b.length && b[i] === 0xff; i += 2 + v.getUint16(i + 2)) {
		const m = b[i + 1];
		if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { width: v.getUint16(i + 7), height: v.getUint16(i + 5) };
	}
	return null;
}

/** 全角文字を2文字分として数えた表示幅。 */
export function textWidth(s: string): number {
	let n = 0;
	for (const ch of s) n += /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE6F\uFF00-\uFF60\uFFE0-\uFFE6]|[\u{1F300}-\u{1FAFF}\u{20000}-\u{3FFFD}]/u.test(ch) ? 2 : 1;
	return n;
}

const LINE = 18;

function fitSheet(sheet: SheetModel, areas: Rect[], ctx: Ctx): void {
	const { autoWidth, autoHeight } = ctx.opts;
	const width = new Map<number, number>();
	const linesOf = (x: Cell): string[] => String(x.text || (x.v ?? "")).split("\n");
	for (const [r1, c1, r2, c2] of areas) {
		for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
			const x = sheet.rows.get(r)?.get(c);
			// 見出し行にはフィルターボタンの分の余白を加える
			if (x) width.set(c, Math.max(width.get(c) ?? 0, ...linesOf(x).map((l) => textWidth(l) * 1.1 + (r === r1 ? 4 : 2))));
		}
	}
	if (autoWidth) for (const [c, w] of width) sheet.colDims.set(c, { ...sheet.colDims.get(c), w: Math.round(Math.min(60, Math.max(8, w)) * 10) / 10 });
	if (!autoHeight) return;
	for (const [r1, c1, r2, c2] of areas) {
		for (let r = r1; r <= r2; r++) {
			let lines = 1;
			for (let c = c1; c <= c2; c++) {
				const x = sheet.rows.get(r)?.get(c);
				const w = (sheet.colDims.get(c)?.w ?? 8.43) - 1;
				if (x) lines = Math.max(lines, linesOf(x).reduce((n, l) => n + Math.max(1, Math.ceil(textWidth(l) / w)), 0));
			}
			if (lines > 1) {
				const d = sheet.rowDims.get(r) ?? {};
				sheet.rowDims.set(r, { ...d, h: Math.min(409, Math.max(d.h ?? 0, lines * LINE)) });
			}
		}
	}
}

/* ---------- 補助メタデータを使った復元 ---------- */

/** 本文のブロックを、出力時のブロックと対応付ける。順序が入れ替わる対応は採用しない。 */
function matchBlocks(md: MdBlock[], old: BlockMeta[]): number[] {
	const match = md.map(() => -1);
	const used = new Set<number>();
	const pair = (i: number, o: number): void => {
		match[i] = o;
		used.add(o);
	};
	const oldTables = old.flatMap((b, i) => (b.kind === "table" ? [i] : []));
	const mdTables = md.flatMap((b, i) => (b.kind === "table" ? [i] : []));
	if (oldTables.length === mdTables.length) mdTables.forEach((i, k) => pair(i, oldTables[k]));
	else {
		let last = -1;
		for (const i of mdTables) {
			const head = (md[i] as MdTable).rows[0].map((c) => hash(parseCell(c).text));
			let best = -1;
			let score = 0.5;
			for (const o of oldTables) {
				if (o <= last || used.has(o)) continue;
				const h = (old[o] as BlockMeta & { kind: "table" }).h[0];
				const s = head.filter((x) => h.includes(x)).length / Math.max(h.length, head.length);
				if (s >= score && s > (best < 0 ? 0 : score)) [best, score] = [o, s];
			}
			if (best >= 0) {
				pair(i, best);
				last = best;
			}
		}
	}
	const limits = (i: number): [number, number] => {
		let lo = -1;
		let hi = old.length;
		for (let k = i - 1; k >= 0 && lo < 0; k--) lo = match[k];
		for (let k = i + 1; k < md.length && hi === old.length; k++) if (match[k] >= 0) hi = match[k];
		return [lo, hi];
	};
	md.forEach((b, i) => {
		if (b.kind !== "text" || !b.lines.length) return;
		const [lo, hi] = limits(i);
		const h = hash(normalize(b.full));
		const o = old.findIndex((x, k) => k > lo && k < hi && x.kind === "text" && !used.has(k) && x.h === h);
		if (o >= 0) pair(i, o);
	});
	for (let i = 0; i < md.length; i++) {
		const isFree = (k: number): boolean => match[k] < 0 && md[k].kind === "text" && (md[k]).lines.length > 0;
		if (!isFree(i)) continue;
		const run = [i];
		for (let k = i + 1; k < md.length && match[k] < 0; k++) if (isFree(k)) run.push(k);
		const [lo] = limits(i);
		const hi = limits(run[run.length - 1])[1];
		const free = range(lo + 1, hi - 1).filter((k) => !used.has(k) && old[k].kind === "text");
		if (free.length === run.length) run.forEach((k, n) => pair(k, free[n]));
		i = run[run.length - 1];
	}
	return match;
}

interface PlacedTable {
	block: BlockMeta & { kind: "table" };
	md: MdTable;
	/** Markdownの行・列 → 元の添字 */
	rowOf: number[];
	colOf: number[];
	/** Markdownの行・列 → 新しいシート座標 */
	rows: number[];
	cols: number[];
	colMap: Map<number, number | null>;
	maxCol: number;
	colShift: number;
}

function buildFromMeta(name: string, blocks: MdBlock[] | null, sm: SheetMeta, meta: Metadata, ctx: Ctx): { sheet: SheetModel; map: SheetMap } {
	const old = sm.model;
	const where = `シート「${name}」`;
	const sheet = emptySheet(name);
	sheet.state = old.state;
	const md = blocks ?? [];
	const match = blocks ? matchBlocks(md, sm.blocks) : [];
	const oldMax = Math.max(1, ...old.rows.keys(), ...old.rowDims.keys());

	// 1. 新しい行の並びを決める
	const deleted = new Set<number>();
	if (blocks) {
		sm.blocks.forEach((b, i) => {
			if (!match.includes(i)) for (const r of b.kind === "table" ? b.rows : [b.row]) deleted.add(r);
		});
	}
	type Item = { o?: number; b?: number; i?: number };
	const items: Item[] = [];
	const tables = new Map<number, PlacedTable>();
	let p = 1;
	let changed = deleted.size > 0;
	let uncertain = 0;
	let reordered = false;
	const gap = (end: number): void => {
		for (; p <= end; p++) if (!deleted.has(p)) items.push({ o: p });
	};
	md.forEach((b, bi) => {
		const ob = match[bi] >= 0 ? sm.blocks[match[bi]] : null;
		if (!ob) {
			const n = b.kind === "table" ? b.rows.length : ctx.opts.includeText ? b.lines.length : 0;
			if (b.kind === "text" && !ctx.opts.includeText && b.lines.length) ctx.count.lostText++;
			if (!n) return;
			changed = true;
			items.push({});
			for (let i = 0; i < n; i++) items.push({ b: bi, i });
			return;
		}
		if (ob.kind === "text") {
			gap(ob.row - 1);
			items.push({ o: ob.row, b: bi, i: 0 });
			p = ob.row + 1;
			return;
		}
		const t = b as MdTable;
		const a = alignTables(ob.h, t.rows.map((r) => r.map((c) => hash(parseCell(c).text))), BLANK);
		uncertain += a.uncertain;
		reordered ||= a.reordered;
		if (a.rows.length !== ob.rows.length || a.rows.some((o, i) => o !== i) || a.cols.length !== ob.cols.length || a.cols.some((o, i) => o !== i)) changed = true;
		gap(ob.rows[0] - 1);
		const lastRow = ob.rows[ob.rows.length - 1];
		const inTable = new Set(ob.rows);
		const alive = new Set(a.rows);
		// 出力しなかった行（非表示行、縦結合に覆われた行）は、直前の行に付けて移動する
		const trailing = (idx: number): number[] => {
			const out: number[] = [];
			for (let k = idx; k < ob.rows.length && (k === idx || !alive.has(k)); k++) {
				for (let r = ob.rows[k] + 1; r < (ob.rows[k + 1] ?? lastRow + 1); r++) if (!inTable.has(r) && (k === idx || old.rowDims.get(r)?.hidden)) out.push(r);
			}
			return out;
		};
		a.rows.forEach((o, i) => {
			items.push(o >= 0 ? { o: ob.rows[o], b: bi, i } : { b: bi, i });
			if (o >= 0) for (const r of trailing(o)) items.push({ o: r });
		});
		p = lastRow + 1;

		// 列も同様に、出力しなかった列を直前の列に付けて並べる
		const first = ob.cols[0];
		const maxCol = ob.cols[ob.cols.length - 1];
		const shown = new Set(ob.cols);
		const colMap = new Map<number, number | null>(range(first, maxCol).map((c) => [c, null]));
		const cols: number[] = [];
		const aliveCols = new Set(a.cols);
		let next = first;
		a.cols.forEach((o, j) => {
			cols[j] = next;
			if (o >= 0) {
				colMap.set(ob.cols[o], next++);
				for (let k = o; k < ob.cols.length && (k === o || !aliveCols.has(k)); k++) {
					for (let c = ob.cols[k] + 1; c < (ob.cols[k + 1] ?? maxCol + 1); c++) if (!shown.has(c) && (k === o || old.colDims.get(c)?.hidden)) colMap.set(c, next++);
				}
			} else next++;
		});
		tables.set(bi, { block: ob, md: t, rowOf: a.rows, colOf: a.cols, rows: [], cols, colMap, maxCol, colShift: next - 1 - maxCol });
	});
	gap(oldMax);

	// 2. 元の行 → 新しい行、元の行 → 属する表
	const rowMap = new Map<number, number>();
	const tableOfRow = new Map<number, PlacedTable>();
	items.forEach((it, k) => {
		const r = k + 1;
		if (it.o !== undefined) rowMap.set(it.o, r);
		const t = it.b === undefined ? undefined : tables.get(it.b);
		if (t) t.rows[it.i!] = r;
	});
	for (const t of tables.values()) for (let r = t.block.rows[0]; r <= t.block.rows[t.block.rows.length - 1]; r++) tableOfRow.set(r, t);
	const shift = items.length - oldMax;
	const main = [...tables.values()].sort((a, b) => b.block.rows.length - a.block.rows.length)[0] as PlacedTable | undefined;
	const colIn = (t: PlacedTable | undefined, c: number): number | null => {
		if (!t || c < t.block.cols[0]) return c;
		return c > t.maxCol ? c + t.colShift : (t.colMap.get(c) ?? null);
	};
	const map: SheetMap = {
		name,
		identity: !changed && name === old.name,
		maxRow: oldMax,
		row: (r) => (r > oldMax ? r + shift : (rowMap.get(r) ?? null)),
		// 列全体への参照（表の外の行として渡される）には、最も大きい表の列の対応を使う
		col: (r, c) => colIn(r > oldMax ? main : tableOfRow.get(r), c),
	};
	const colChanged = [...tables.values()].filter((t) => t.colShift !== 0 || t.colOf.some((o, i) => o !== i));
	if (colChanged.length && tables.size > 1) ctx.issues.push({ level: "warn", message: `${where}では一部の表だけ列構成が変わっています。列幅などは最も大きい表に合わせました。` });
	if (uncertain) ctx.issues.push({ level: "warn", message: `${where}の ${uncertain} 行は元の行を特定できないため、元の書式・数式を適用していません。` });
	if (reordered) ctx.issues.push({ level: "info", message: `${where}の行の並び順が変わっています。書式と数式は行に合わせて移動しました。` });

	// 3. セル
	items.forEach((it, k) => {
		const r = k + 1;
		const t = it.b === undefined ? undefined : tables.get(it.b);
		if (it.o !== undefined) {
			for (const [c, x] of old.rows.get(it.o) ?? []) {
				const nc = map.col(it.o, c);
				if (nc === null) continue;
				const copy = { ...x };
				if (copy.f) ctx.pending.push({ cell: copy, sheet: old.name, row: it.o });
				put(sheet, r, nc, copy);
			}
			const d = old.rowDims.get(it.o);
			if (d) sheet.rowDims.set(r, { ...d });
		}
		if (it.b === undefined) return;
		const b = md[it.b];
		if (b.kind === "text") {
			const ob = match[it.b] >= 0 ? (sm.blocks[match[it.b]] as BlockMeta & { kind: "text" }) : null;
			if (!ob) {
				const l = b.lines[it.i!];
				put(sheet, r, 1, { t: "s", v: l.text, text: l.text });
			} else if (hash(normalize(b.full)) !== ob.h) {
				const prev = sheet.rows.get(r)?.get(ob.col);
				put(sheet, r, ob.col, editedCell(parseCell(b.raw.replace(/\n/g, "<br>")), prev, undefined, ctx));
			}
			return;
		}
		if (!t) {
			const inserted = md[it.b] as MdTable;
			if (it.i === 0) writeTable(sheet, inserted, r, ctx);
			return;
		}
		const oi = t.rowOf[it.i!];
		b.rows[it.i!].forEach((raw, j) => {
			const oj = t.colOf[j];
			const cell = restoreCell(sheet, t, meta, raw, it.i!, j, oi, oj, old, ctx);
			const c = t.cols[j];
			if (cell) put(sheet, r, c, cell);
			else sheet.rows.get(r)?.delete(c);
		});
	});

	// 4. シート付帯情報
	for (const [c, d] of old.colDims) {
		const nc = colIn(main, c);
		if (nc !== null) sheet.colDims.set(nc, { ...d });
	}
	sheet.merges = mapMerges(old, map, sheet, where, ctx);
	sheet.extras = structuredClone(old.extras);
	if (sheet.extras.tables) {
		sheet.extras.tables = sheet.extras.tables.flatMap((t) => moveTable(t, map, [...tables.values()]) ?? []);
		settleTables(sheet, where, ctx.issues);
	}
	placeOldImages(sheet, old, md, meta, map, colIn.bind(null, main), ctx);
	const added = [...tables.values()].flatMap((t) => t.colOf.flatMap((o, j) => (o < 0 ? [t.cols[j]] : [])));
	if (added.length && ctx.opts.autoWidth) {
		const last = items.length;
		const tmp = emptySheet(name);
		tmp.rows = sheet.rows;
		fitSheet(tmp, [[1, 1, last, Math.max(...added)]], { ...ctx, opts: { ...ctx.opts, autoHeight: false } });
		for (const c of added) if (!sheet.colDims.has(c)) sheet.colDims.set(c, { w: tmp.colDims.get(c)?.w ?? 10 });
	}
	return { sheet, map };
}

/** Markdownのセルと元のセルを照合し、変わっていなければ元の値・数式・書式をそのまま使う。 */
function restoreCell(
	sheet: SheetModel, t: PlacedTable, meta: Metadata, raw: string, i: number, j: number, oi: number, oj: number, old: SheetModel, ctx: Ctx
): Cell | undefined {
	const p = parseCell(raw);
	const self: [number, number] = [t.rows[i], t.cols[j]];
	for (const img of p.inline.images) placeImage(sheet, img, self[0] - 1, self[1] - 1, ctx, true);
	if (oi < 0 || oj < 0) {
		// 追加された行・列: 直前の行と同じ列の書式だけを引き継ぐ
		const above = i > 1 ? sheet.rows.get(t.rows[i - 1])?.get(self[1]) : undefined;
		const cell = freshCell(p, ctx, i === 0 || (oj >= 0 && textColumn(old, t, oj)));
		if (p.formula) setFormula(cell, p.formula, t.rows, t.cols, self, ctx);
		const base = above?.s !== undefined ? ctx.styles.list[above.s] : undefined;
		if (base) {
			const own = cell.s === undefined ? {} : ctx.styles.list[cell.s];
			const s = ctx.styles.add({ ...base, ...own, ...(base.numFmt && cell.t === "n" ? { numFmt: base.numFmt } : {}) });
			if (s !== undefined) cell.s = s;
		}
		return cell.t === "z" && cell.s === undefined && !cell.f ? undefined : cell;
	}
	const key = `${t.block.rows[oi]},${t.block.cols[oj]}`;
	const prev = sheet.rows.get(self[0])?.get(self[1]);
	const pf = t.block.pf[key] ?? null;
	const same = hash(p.text) === t.block.h[oi][oj];
	let cell: Cell | undefined;
	if (p.formula === pf && (same || pf !== null)) {
		cell = prev;
		// Power Tablesが再計算した結果を、数式の計算結果として反映する
		if (!same && cell) {
			const x = inferValue(p.text);
			cell.v = x.v;
			cell.t = x.t;
		}
		if (cell && !cell.f) {
			const url = p.inline.links[0]?.url;
			if (cell.link ? url !== undefined && url !== decodeUrl(linkUrl(cell.link)) : url !== undefined && p.inline.links.length === 1) cell.link = url;
			else if (cell.link && url === undefined) delete cell.link;
		}
	} else {
		cell = editedCell(p, prev, textColumn(old, t, oj) || i === 0, ctx);
		if (p.formula) setFormula(cell, p.formula, t.rows, t.cols, self, ctx);
		else if (prev?.f) ctx.count.overwritten++;
	}
	if (cell && meta.options.mode === "preserve" && meta.options.embedColors) {
		const was = cellColors(cell.s === undefined ? undefined : ctx.styles.list[cell.s]);
		const now = { bg: toArgb(p.bg), fg: toArgb(p.fg) };
		// 見出し行の色はMarkdownに出力していないため、色指定がなければ元の書式を維持する
		if (i === 0 && !now.bg && !now.fg) return cell;
		if (now.bg !== toArgb(was.bg)) {
			const s = ctx.styles.with(cell.s, { fill: now.bg ? { type: "pattern", pattern: "solid", fgColor: { argb: now.bg } } : { type: "pattern", pattern: "none" } });
			if (s !== undefined) cell.s = s;
		}
		if (now.fg !== toArgb(was.fg) && now.fg) {
			const s = ctx.styles.with(cell.s, { font: { color: { argb: now.fg } } });
			if (s !== undefined) cell.s = s;
		}
	}
	return cell;
}

/** 元の列が文字列の列なら、品番などが数値に変わらないように文字列として扱う。 */
function textColumn(old: SheetModel, t: PlacedTable, oj: number): boolean {
	const c = t.block.cols[oj];
	let text = 0;
	let other = 0;
	for (const r of t.block.rows.slice(1, 200)) {
		const x = old.rows.get(r)?.get(c);
		if (!x || x.v === null) continue;
		if (x.t === "s") text++;
		else other++;
	}
	return text > other;
}

function editedCell(p: Parsed, prev: Cell | undefined, textual: boolean | undefined, ctx: Ctx): Cell {
	const cell = freshCell(p, ctx, prev && prev.v !== null ? prev.t === "s" : !!textual);
	if (prev?.note) cell.note = prev.note;
	if (prev?.s === undefined) return cell;
	const style = ctx.styles.list[prev.s];
	if (prev.t === "n" && cell.t === "s" && typeof cell.v === "string") {
		// 「3 個」のように単位付きの表示形式だった場合は、数値の部分だけを取り出す
		const re = /^(\D*?)(-?[\d,]+(?:\.\d+)?)(\D*)$/;
		const a = re.exec(displayText("n", prev.v, style.numFmt, "excel"));
		const b = re.exec(cell.v);
		if (a && b && a[1] === b[1] && a[3] === b[3]) Object.assign(cell, { t: "n", v: Number(b[2].replace(/,/g, "")) });
	}
	const own = cell.s === undefined ? undefined : ctx.styles.list[cell.s].numFmt;
	const keepFmt = cell.t === "s" || cell.t === "z" || !!style.numFmt || !own;
	const s = keepFmt ? prev.s : ctx.styles.with(prev.s, { numFmt: own });
	if (s !== undefined) cell.s = s;
	return cell;
}

/** 行・列の追加や削除に合わせてテーブルの範囲を移す。末尾に追加した行と列もテーブルに含める。 */
function moveTable(t: TablePart, map: SheetMap, placed: PlacedTable[]): TablePart | null {
	const rect = parseRect(t.ref);
	if (!rect) return null;
	const [r1, c1, r2, c2] = rect;
	const present = (l: (number | null)[]): number[] => l.filter((x): x is number => x !== null);
	const rows = present(range(r1, r2).map(map.row));
	if (!rows.length || (t.header && map.row(r1) !== Math.min(...rows)) || (t.totals && map.row(r2) !== Math.max(...rows))) return null;
	const cols = range(c1, c2).map((c) => map.col(r1, c));
	if (!present(cols).length) return null;
	let bottom = Math.max(...rows);
	let right = Math.max(...present(cols));
	const left = Math.min(...present(cols));
	const p = placed.find((x) => x.block.rows.includes(r1) && x.block.cols.some((c) => c >= c1 && c <= c2));
	if (p) {
		if (!t.totals) for (let i = p.rows.indexOf(bottom) + 1; i > 0 && p.rowOf[i] === -1 && p.rows[i] === bottom + 1; i++) bottom++;
		for (let j = p.cols.indexOf(right) + 1; j > 0 && p.colOf[j] === -1 && p.cols[j] === right + 1; j++) right++;
	}
	const from = range(left, right).map((c) => cols.indexOf(c));
	const same = from.length === t.columns.length && from.every((o, i) => o === i);
	return {
		...t, ref: rectRef([Math.min(...rows), left, bottom, right]),
		columns: from.map((o) => t.columns[o] ?? ""), details: from.map((o) => ({ ...t.details[o] })),
		filter: same || t.filter === null ? t.filter : "",
	};
}

function mapMerges(old: SheetModel, map: SheetMap, sheet: SheetModel, where: string, ctx: Ctx): Rect[] {
	const out: Rect[] = [];
	let dropped = 0;
	for (const [r1, c1, r2, c2] of old.merges) {
		const rows = range(r1, Math.min(r2, map.maxRow)).map(map.row).filter((x): x is number => x !== null);
		const cols = range(c1, c2).map((c) => map.col(r1, c)).filter((x): x is number => x !== null);
		if (!rows.length || !cols.length) continue;
		const up = (l: number[]): boolean => l.every((x, i) => i === 0 || x > l[i - 1]);
		const extra = Math.max(0, r2 - map.maxRow);
		const rect: Rect = [rows[0], cols[0], rows[rows.length - 1] + extra, cols[cols.length - 1]];
		if (!up(rows) || !up(cols)) {
			dropped++;
			continue;
		}
		if (rect[0] === rect[2] && rect[1] === rect[3]) continue;
		let filled = false;
		for (let r = rect[0]; r <= rect[2] && !filled; r++) for (const [c, x] of sheet.rows.get(r) ?? []) if (c >= rect[1] && c <= rect[3] && (r !== rect[0] || c !== rect[1]) && x.v !== null && !x.f) filled = true;
		if (filled) dropped++;
		else out.push(rect);
	}
	if (dropped) ctx.issues.push({ level: "warn", message: `${where}のセル結合 ${dropped} 件は、行の移動または結合範囲内への入力があったため解除しました。` });
	return out;
}

function fileName(path: string): string {
	return (path.split("#")[0].split("/").pop() ?? path).toLowerCase();
}

function placeOldImages(sheet: SheetModel, old: SheetModel, md: MdBlock[], meta: Metadata, map: SheetMap, col: (c: number) => number | null, ctx: Ctx): void {
	if (!ctx.opts.restoreImages) return;
	const links = md.flatMap((b) => (b.kind === "text" ? b.images : []));
	const left = [...links];
	let removed = 0;
	for (const p of old.images) {
		const file = meta.images[p.image]?.file;
		if (!file) continue;
		const at = left.findIndex((l) => fileName(l) === fileName(file));
		const link = at >= 0 ? left.splice(at, 1)[0] : links.find((l) => fileName(l) === fileName(file));
		if (!link) {
			removed++;
			continue;
		}
		const image = imageIndex(link, ctx);
		if (image === null) continue;
		const move = (a: ImagePlacement["from"]): ImagePlacement["from"] => {
			let r = a.row + 1;
			while (r > 1 && map.row(r) === null) r--;
			let c = a.col + 1;
			while (c > 1 && col(c) === null) c--;
			return { ...a, row: (map.row(r) ?? 1) - 1, col: (col(c) ?? 1) - 1 };
		};
		sheet.images.push({ ...p, image, from: move(p.from), ...(p.to ? { to: move(p.to) } : {}) });
	}
	if (removed) ctx.issues.push({ level: "info", message: `Markdownから削除された画像 ${removed} 件は復元していません。` });
	let row = Math.max(0, ...sheet.rows.keys()) + 1;
	for (const l of left) row = placeImage(sheet, l, row, 0, ctx, false) + 1;
}

/* ---------- 数式・範囲の移動 ---------- */

function mapRef(r: Ref, own: string, maps: Map<string, SheetMap>): Ref | null | "missing" {
	const m = maps.get((r.sheet ?? own).toLowerCase());
	if (!m) return "missing";
	const sheet = r.sheet === null ? null : m.name;
	if (m.identity) return { ...r, sheet };
	if (r.kind === "cols") {
		const c = [m.col(m.maxRow + 1, r.c1), m.col(m.maxRow + 1, r.c2)];
		return c[0] === null || c[1] === null ? null : { ...r, sheet, c1: c[0], c2: c[1] };
	}
	const rows: number[] = [];
	const lo = Math.min(r.r1, r.r2);
	const hi = Math.max(r.r1, r.r2);
	for (let y = lo; y <= Math.min(hi, m.maxRow); y++) {
		const n = m.row(y);
		if (n !== null) rows.push(n);
	}
	if (hi > m.maxRow) rows.push(m.row(hi)!, m.row(Math.max(lo, m.maxRow + 1))!);
	const cols: number[] = [];
	if (r.kind === "rows") cols.push(r.c1, r.c2);
	else for (let c = Math.min(r.c1, r.c2); c <= Math.max(r.c1, r.c2); c++) {
		const n = m.col(lo, c);
		if (n !== null) cols.push(n);
	}
	if (!rows.length || !cols.length) return null;
	const [r1, r2] = rows.reduce(([a, b], x) => [Math.min(a, x), Math.max(b, x)], [Infinity, 0]);
	return { ...r, sheet, r1, r2, c1: Math.min(...cols), c2: Math.max(...cols) };
}

function relocate(ctx: Ctx, maps: Map<string, SheetMap>, sheets: SheetModel[], meta: Metadata): { name: string; ranges: string[] }[] {
	const move = (f: string, own: string): string | null => {
		if ([...maps.values()].every((m) => m.identity) && meta.sheets.length === maps.size) return f;
		let missing = false;
		const out = mapFormula(f, (r) => {
			const x = mapRef(r, own, maps);
			if (x === "missing") {
				missing = true;
				return r;
			}
			return x;
		});
		return missing ? null : out;
	};
	for (const { cell, sheet } of ctx.pending) {
		if (!cell.f) continue;
		const f = move(cell.f, sheet);
		if (f === null) {
			delete cell.f;
			delete cell.arr;
			ctx.count.formulaLost++;
			continue;
		}
		cell.f = f;
		if (cell.arr) {
			const a = move(cell.arr, sheet);
			if (a && !a.includes("#REF!")) cell.arr = a;
			else delete cell.arr;
		}
	}
	for (const s of meta.sheets) {
		const m = maps.get(s.model.name.toLowerCase());
		const sheet = m && sheets.find((x) => x.name === m.name);
		if (!sheet || m.identity) continue;
		const own = s.model.name;
		const ranges = (ref: string): string => ref.split(/\s+/).map((r) => move(r, own)).filter((r): r is string => r !== null && !r.includes("#REF!")).join(" ");
		const x = sheet.extras;
		const formulae = <T extends { formulae?: unknown[] }>(rule: T): T => (rule.formulae ? { ...rule, formulae: rule.formulae.map((f) => (typeof f === "string" ? (move(f, own) ?? f) : f)) } : rule);
		if (x.autoFilter) {
			const r = ranges(x.autoFilter);
			if (r && parseRect(r)) x.autoFilter = r;
			else delete x.autoFilter;
		}
		if (x.conditional) x.conditional = x.conditional.map((c) => ({ ...c, ref: ranges(c.ref), rules: c.rules.map(formulae) })).filter((c) => c.ref);
		if (x.validations) x.validations = Object.fromEntries(Object.entries(x.validations).map(([k, v]) => [ranges(k), formulae(v)] as const).filter(([k]) => k));
		const area = (x.pageSetup as { printArea?: string } | undefined)?.printArea;
		if (area) (x.pageSetup as { printArea?: string }).printArea = area.split(/&&|,/).map((r) => ranges(r)).filter(Boolean).join("&&");
	}
	const names: { name: string; ranges: string[] }[] = [];
	for (const n of meta.names) {
		const ranges = n.ranges.map((r) => move(r, "")).filter((r): r is string => r !== null && !r.includes("#REF!"));
		if (ranges.length) names.push({ name: n.name, ranges });
	}
	return names;
}
