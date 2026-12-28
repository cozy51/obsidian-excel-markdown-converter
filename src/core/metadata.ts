import { parseRect, rectRef } from "./a1";
import type { Cell, CellType, ColDim, DefinedName, ExcelToMdOptions, ImagePlacement, Rect, RowDim, SheetExtras, SheetModel, StyleJson, TextRun, WorkbookModel } from "./types";

export const META_FORMAT = "excel-markdown-converter";
export const META_VERSION = 1;

/** 出力したMarkdownの表・段落と、元のセルとの対応。h は出力文字列のハッシュで、編集の検出に使う。 */
export type BlockMeta =
	| { kind: "table"; rows: number[]; cols: number[]; h: string[][]; pf: Record<string, string> }
	| { kind: "text"; row: number; col: number; h: string };

export interface SheetMeta {
	model: SheetModel;
	/** Markdownに出力したか（非表示シートを除外した場合は false） */
	emitted: boolean;
	blocks: BlockMeta[];
}

export interface Metadata {
	created: string;
	source: { name: string; ext: string; size: number };
	options: Pick<ExcelToMdOptions, "layout" | "mode" | "embedColors" | "dateStyle" | "mergedCells" | "keepComments" | "extractImages">;
	styles: StyleJson[];
	images: { ext: string; file: string }[];
	names: DefinedName[];
	theme?: string;
	sheets: SheetMeta[];
}

type CellExtra = Pick<Cell, "f" | "arr" | "runs" | "link" | "tip" | "note">;
type CellTuple = [c: number, t: CellType, v: Cell["v"], s: number | null, x?: CellExtra];

function packNumbers(list: number[]): string {
	const out: string[] = [];
	for (let i = 0; i < list.length; ) {
		let j = i;
		while (list[j + 1] === list[j] + 1) j++;
		out.push(i === j ? String(list[i]) : `${list[i]}-${list[j]}`);
		i = j + 1;
	}
	return out.join(",");
}

function unpackNumbers(s: string): number[] {
	return s.split(",").filter(Boolean).flatMap((p) => {
		const [a, b] = p.split("-").map(Number);
		if (b !== undefined && (b < a || b - a > 1048576)) throw new Error("範囲が不正です");
		return b === undefined ? [a] : Array.from({ length: b - a + 1 }, (_, i) => a + i);
	});
}

/** 差分が行単位で読めるように、シートの1行を1行のJSONとして出力する（Obsidian Git向け）。 */
export function serializeMetadata(m: Metadata): string {
	const j = (v: unknown): string => JSON.stringify(v);
	const list = (items: string[], indent: string): string => (items.length ? `[\n${items.map((x) => indent + "\t" + x).join(",\n")}\n${indent}]` : "[]");
	const sheets = m.sheets.map(({ model: s, emitted, blocks }) => {
		const rows = [...s.rows].map(([r, cells]) =>
			j([r, [...cells].map(([c, x]): CellTuple => {
				const extra: CellExtra = {};
				if (x.f !== undefined) extra.f = x.f;
				if (x.arr) extra.arr = x.arr;
				if (x.runs) extra.runs = x.runs;
				if (x.link) extra.link = x.link;
				if (x.tip) extra.tip = x.tip;
				if (x.note) extra.note = x.note;
				return Object.keys(extra).length ? [c, x.t, x.v, x.s ?? null, extra] : [c, x.t, x.v, x.s ?? null];
			})])
		);
		const blk = blocks.map((b) =>
			b.kind === "text"
				? j(b)
				: `{"kind":"table","rows":${j(packNumbers(b.rows))},"cols":${j(packNumbers(b.cols))},"pf":${j(b.pf)},"h":${list(b.h.map((h) => j(h.join(" "))), "\t\t\t\t")}}`
		);
		return [
			"{",
			`\t\t\t"name": ${j(s.name)}, "state": ${j(s.state)}, "emitted": ${j(emitted)},`,
			`\t\t\t"merges": ${j(s.merges.map(rectRef))},`,
			`\t\t\t"colDims": ${j([...s.colDims])},`,
			`\t\t\t"rowDims": ${j([...s.rowDims])},`,
			`\t\t\t"images": ${j(s.images)},`,
			`\t\t\t"charts": ${j(s.charts)},`,
			`\t\t\t"shapes": ${j(s.shapes)},`,
			`\t\t\t"extras": ${j(s.extras)},`,
			`\t\t\t"blocks": ${list(blk, "\t\t\t")},`,
			`\t\t\t"rows": ${list(rows, "\t\t\t")}`,
			"\t\t}",
		].join("\n");
	});
	return (
		[
			"{",
			`\t"format": ${j(META_FORMAT)},`,
			`\t"version": ${META_VERSION},`,
			`\t"created": ${j(m.created)},`,
			`\t"source": ${j(m.source)},`,
			`\t"options": ${j(m.options)},`,
			`\t"styles": ${list(m.styles.map(j), "\t")},`,
			`\t"images": ${list(m.images.map(j), "\t")},`,
			`\t"names": ${j(m.names)},`,
			...(m.theme ? [`\t"theme": ${j(m.theme)},`] : []),
			`\t"sheets": ${list(sheets, "\t")}`,
			"}",
		].join("\n") + "\n"
	);
}

const TYPES = new Set(["s", "n", "d", "b", "e", "z"]);

/** 補助メタデータを読み込む。形式・バージョンが不正な場合は理由付きの例外を投げる。 */
export function parseMetadata(text: string): Metadata {
	let raw: Record<string, unknown>;
	try {
		raw = JSON.parse(text) as Record<string, unknown>;
	} catch {
		throw new Error("補助メタデータが壊れています（JSONとして読み取れません）。");
	}
	if (raw?.format !== META_FORMAT) throw new Error("補助メタデータの形式が違います。");
	if (typeof raw.version !== "number" || raw.version > META_VERSION) throw new Error(`補助メタデータのバージョン(${String(raw.version)})に対応していません。プラグインを更新してください。`);
	try {
		return upgrade(raw);
	} catch {
		throw new Error("補助メタデータの内容が不正です。");
	}
}

/** 将来の版では、ここで旧バージョンからの変換を行う。 */
function upgrade(raw: Record<string, unknown>): Metadata {
	const styles = raw.styles as StyleJson[];
	const images = raw.images as { ext: string; file: string }[];
	const sheets = (raw.sheets as Record<string, unknown>[]).map((s): SheetMeta => {
		const rows = new Map<number, Map<number, Cell>>();
		for (const [r, cells] of s.rows as [number, CellTuple[]][]) {
			const map = new Map<number, Cell>();
			for (const [c, t, v, si, x] of cells) {
				if (!TYPES.has(t) || !Number.isInteger(c)) throw new Error("cell");
				const cell: Cell = { t, v, text: "", ...x };
				if (si !== null && styles[si]) cell.s = si;
				map.set(c, cell);
			}
			rows.set(r, map);
		}
		const model: SheetModel = {
			name: String(s.name),
			state: s.state as SheetModel["state"],
			rows,
			merges: (s.merges as string[]).map(parseRect).filter((x): x is Rect => x !== null),
			rowDims: new Map(s.rowDims as [number, RowDim][]),
			colDims: new Map(s.colDims as [number, ColDim][]),
			images: (s.images as ImagePlacement[]).filter((i) => images[i.image]),
			charts: s.charts as SheetModel["charts"],
			shapes: s.shapes as SheetModel["shapes"],
			extras: s.extras as SheetExtras,
		};
		const blocks = (s.blocks as Record<string, unknown>[]).map((b): BlockMeta => {
			if (b.kind === "text") return { kind: "text", row: Number(b.row), col: Number(b.col), h: String(b.h) };
			const t = { kind: "table" as const, rows: unpackNumbers(String(b.rows)), cols: unpackNumbers(String(b.cols)), h: (b.h as string[]).map((h) => h.split(" ")), pf: b.pf as Record<string, string> };
			if (t.h.length !== t.rows.length || t.h.some((h) => h.length !== t.cols.length)) throw new Error("block");
			return t;
		});
		return { model, emitted: s.emitted !== false, blocks };
	});
	return {
		created: String(raw.created),
		source: raw.source as Metadata["source"],
		options: raw.options as Metadata["options"],
		styles,
		images,
		names: raw.names as DefinedName[],
		...(typeof raw.theme === "string" ? { theme: raw.theme } : {}),
		sheets,
	};
}

export function toWorkbook(m: Metadata): WorkbookModel {
	return { sheets: m.sheets.map((s) => s.model), styles: m.styles, images: [], names: m.names };
}

export type { TextRun };
