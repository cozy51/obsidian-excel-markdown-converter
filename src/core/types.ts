import type { Style } from "exceljs";

/** s=文字列 n=数値 d=日付・時刻(シリアル値) b=論理値 e=エラー値 z=空(書式のみ) */
export type CellType = "s" | "n" | "d" | "b" | "e" | "z";
export type StyleJson = Partial<Style>;

export interface TextRun {
	text: string;
	font?: StyleJson["font"];
}

export interface Cell {
	t: CellType;
	v: string | number | boolean | null;
	/** 画面表示用の文字列（書式適用済み） */
	text: string;
	/** 数式（先頭の = を除く） */
	f?: string;
	/** 配列数式の適用範囲 */
	arr?: string;
	runs?: TextRun[];
	link?: string;
	tip?: string;
	note?: string;
	/** WorkbookModel.styles の添字 */
	s?: number;
}

export type Rect = [r1: number, c1: number, r2: number, c2: number];

export interface Anchor {
	/** 0始まりの行・列とEMU単位のオフセット */
	col: number;
	row: number;
	colOff: number;
	rowOff: number;
}

export interface ImagePlacement {
	image: number;
	name: string;
	from: Anchor;
	to?: Anchor;
	/** ピクセル単位の大きさ */
	ext?: { width: number; height: number };
}

export interface ImageData {
	ext: string;
	bytes: Uint8Array;
	/** Vault上の保存先（保存後に確定） */
	file?: string;
}

export interface ChartInfo {
	type: string;
	title: string;
	series: { name: string; ref: string }[];
	cell: string;
}

export interface ShapeInfo {
	name: string;
	text: string;
	cell: string;
}

export interface RowDim {
	h?: number;
	hidden?: boolean;
	s?: number;
}

export interface ColDim {
	w?: number;
	hidden?: boolean;
	s?: number;
}

export interface SheetModel {
	name: string;
	state: "visible" | "hidden" | "veryHidden";
	/** 行番号→列番号→セル（いずれも1始まり） */
	rows: Map<number, Map<number, Cell>>;
	merges: Rect[];
	rowDims: Map<number, RowDim>;
	colDims: Map<number, ColDim>;
	images: ImagePlacement[];
	charts: ChartInfo[];
	shapes: ShapeInfo[];
	/** ExcelJS形式のまま保持するシート付帯情報 */
	extras: SheetExtras;
}

/** Excelのテーブル機能（挿入 → テーブル） */
export interface TablePart {
	name: string;
	ref: string;
	header: boolean;
	totals: boolean;
	/** フィルターのボタンがなければ null。あれば絞り込み条件のXML（条件なしは空文字） */
	filter: string | null;
	columns: string[];
	/** 列ごとの、集計行の文字・関数・式と、計算列の式 */
	details: { label?: string; fn?: string; total?: string; calc?: string }[];
	style: { name: string; first: boolean; last: boolean; rows: boolean; cols: boolean } | null;
}

export interface SheetExtras {
	tables?: TablePart[];
	views?: unknown[];
	autoFilter?: string;
	conditional?: { ref: string; rules: { formulae?: unknown[] }[] }[];
	validations?: Record<string, { formulae?: unknown[] }>;
	pageSetup?: Record<string, unknown>;
	headerFooter?: Record<string, unknown>;
	tabColor?: Record<string, unknown>;
	defaultRowHeight?: number;
	defaultColWidth?: number;
}

export interface DefinedName {
	name: string;
	ranges: string[];
}

export interface WorkbookModel {
	sheets: SheetModel[];
	styles: StyleJson[];
	images: ImageData[];
	names: DefinedName[];
	/** テーマのXML。標準フォントとテーブルスタイルの色を決める */
	theme?: string;
}

export type IssueLevel = "info" | "warn" | "critical";
export interface Issue {
	level: IssueLevel;
	message: string;
}

export interface SheetSummary {
	name: string;
	hidden: boolean;
	rows: number;
	cols: number;
	images: number;
	formulas: number;
	/** 本文の表に出力するセル数と、大きいブックとして軽くした場合のセル数 */
	cells: number;
	lightCells: number;
}

export interface ExcelToMdOptions {
	/** null は全シート */
	sheets: string[] | null;
	layout: "single" | "split";
	mode: "preserve" | "readable";
	/** 表のセルが多いブックは、シートごとに分割し、色と数式のタグを省いて軽くする */
	lightenLarge: boolean;
	/** 表の末尾に続く、入力待ちのひな形の行を本文に出力しない（大きいブックを軽くするときに内部で使う） */
	omitTemplateRows?: boolean;
	includeHiddenSheets: boolean;
	includeHiddenCells: boolean;
	removeBlank: boolean;
	splitTables: boolean;
	keepFormulas: boolean;
	keepResults: boolean;
	embedColors: boolean;
	extractImages: boolean;
	keepComments: boolean;
	saveMeta: boolean;
	mergedCells: "topleft" | "repeat";
	dateStyle: "iso" | "excel";
	addProperties: boolean;
}

export interface MdToExcelOptions {
	sheetMode: "heading" | "table" | "single";
	/** null は全テーブル（添字は文書内の出現順） */
	tables: number[] | null;
	includeText: boolean;
	autoWidth: boolean;
	autoHeight: boolean;
	emphasizeHeader: boolean;
	borders: boolean;
	freezeHeader: boolean;
	autoFilter: boolean;
	restoreImages: boolean;
	restoreFormats: boolean;
}

/** 1つのノートに入れる表のセル数の目安。これを超えるとObsidianでの表示や編集が重くなりやすい */
export const LARGE_CELLS = 5000;

/** 変換と確認画面の両方で使う、軽量化と分割の判定 */
export function lightPlan(sheets: { cells: number; lightCells: number }[], enabled: boolean): { light: boolean; split: boolean } {
	const sum = (k: "cells" | "lightCells"): number => sheets.reduce((n, s) => n + s[k], 0);
	const light = enabled && sum("cells") > LARGE_CELLS;
	return { light, split: light && sheets.length > 1 && sum("lightCells") > LARGE_CELLS };
}

export const DEFAULT_E2M: ExcelToMdOptions = {
	sheets: null,
	layout: "single",
	mode: "preserve",
	lightenLarge: true,
	includeHiddenSheets: true,
	includeHiddenCells: true,
	removeBlank: true,
	splitTables: true,
	keepFormulas: true,
	keepResults: true,
	embedColors: true,
	extractImages: true,
	keepComments: true,
	saveMeta: true,
	mergedCells: "topleft",
	dateStyle: "iso",
	addProperties: true,
};

export const DEFAULT_M2E: MdToExcelOptions = {
	sheetMode: "heading",
	tables: null,
	includeText: true,
	autoWidth: true,
	autoHeight: true,
	emphasizeHeader: true,
	borders: true,
	freezeHeader: true,
	autoFilter: true,
	restoreImages: true,
	restoreFormats: true,
};

export interface FidelityItem {
	label: string;
	total: number;
	kept: number;
	samples: string[];
}

export interface ConversionStats {
	sheets: number;
	tables: number;
	rows: number;
	cols: number;
	images: number;
	formulas: number;
}
