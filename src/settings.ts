import { DEFAULT_E2M, DEFAULT_M2E, type ExcelToMdOptions, type MdToExcelOptions } from "./core/types";

export type OriginalAction = "keep" | "trash" | "backup" | "delete";
export type ConflictPolicy = "ask" | "overwrite" | "skip" | "rename";
/** リンクを変換先へ書き換える条件 */
export type LinkPolicy = "replace" | "always" | "never";
export type ReportPolicy = "never" | "issues" | "always";

export interface PluginSettings {
	excelToMd: ExcelToMdOptions;
	mdToExcel: MdToExcelOptions;
	/** 空欄は変換元と同じフォルダ */
	outputFolder: string;
	imageFolder: string;
	metaFolder: string;
	backupFolder: string;
	reportFolder: string;
	imageLink: "wiki" | "markdown";
	/** 通常の変換後の元ファイル */
	original: OriginalAction;
	/** 「元ファイルを置換」を選んだときの処理 */
	replaceAction: Exclude<OriginalAction, "keep">;
	links: LinkPolicy;
	conflict: ConflictPolicy;
	confirm: boolean;
	/** 変換レポートの自動保存。以前の設定名 report は、初期値が「警告がある場合は保存」だったため引き継がない */
	saveReport: ReportPolicy;
	notify: boolean;
	recursive: boolean;
}

export const DEFAULT_SETTINGS: PluginSettings = {
	excelToMd: DEFAULT_E2M,
	mdToExcel: DEFAULT_M2E,
	outputFolder: "",
	imageFolder: "attachments",
	metaFolder: "attachments/excel-meta",
	backupFolder: "変換前バックアップ",
	reportFolder: "変換レポート",
	imageLink: "wiki",
	original: "keep",
	replaceAction: "trash",
	links: "replace",
	conflict: "ask",
	confirm: true,
	saveReport: "never",
	notify: true,
	recursive: true,
};

export function mergeSettings(saved: Partial<PluginSettings> | null | undefined): PluginSettings {
	const { report: _old, ...rest } = (saved ?? {}) as Partial<PluginSettings> & { report?: unknown };
	return {
		...DEFAULT_SETTINGS,
		...rest,
		excelToMd: { ...DEFAULT_E2M, ...saved?.excelToMd, sheets: null },
		mdToExcel: { ...DEFAULT_M2E, ...saved?.mdToExcel, tables: null },
	};
}

export const ORIGINAL_LABELS: Record<OriginalAction, string> = {
	keep: "元ファイルを残す",
	trash: "ゴミ箱へ移動する",
	backup: "バックアップフォルダへ移動する",
	delete: "完全に削除する",
};
/** メニューで「元のExcelを…」に続ける文字 */
export const REPLACE_LABELS: Record<PluginSettings["replaceAction"], string> = {
	trash: "ゴミ箱へ移動",
	backup: "バックアップへ移動",
	delete: "完全に削除",
};
export const CONFLICT_LABELS: Record<ConflictPolicy, string> = {
	ask: "ファイルごとに確認する",
	overwrite: "上書きする",
	skip: "スキップする",
	rename: "別名で保存する",
};
export const LINK_LABELS: Record<LinkPolicy, string> = {
	replace: "元ファイルを移動・削除するときだけ更新する",
	always: "常に変換先へ更新する",
	never: "更新しない",
};
export const REPORT_LABELS: Record<ReportPolicy, string> = {
	never: "保存しない",
	issues: "警告やエラーがある場合だけ保存する",
	always: "常に保存する",
};
export const LAYOUT_LABELS: Record<ExcelToMdOptions["layout"], string> = {
	single: "全シートを1ファイルにまとめる",
	split: "シートごとにファイルを分割する",
};
export const MODE_LABELS: Record<ExcelToMdOptions["mode"], string> = {
	preserve: "情報保持を優先する",
	readable: "読みやすさを優先する",
};
export const SHEET_MODE_LABELS: Record<MdToExcelOptions["sheetMode"], string> = {
	heading: "見出しごとにシートを作成する",
	table: "テーブルごとにシートを作成する",
	single: "すべてのテーブルを1つのシートに出力する",
};
