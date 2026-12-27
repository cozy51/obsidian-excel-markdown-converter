import type { App } from "obsidian";
import { type EngineApi, CancelledError } from "../worker/client";
import { Transaction, findExisting, join, safeFolder, safeName, uniquePath } from "./files";

export interface RowsOptions {
	sheet: string;
	folder: string;
	/** ノート名に使う列（添字）。null は「シート名_連番」 */
	titleColumn: number | null;
	/** プロパティにする列（添字） */
	columns: number[];
	createBase: boolean;
	existing: "skip" | "rename";
}

export type RowTable = Awaited<ReturnType<EngineApi["readRows"]>>;

export interface RowsResult {
	created: number;
	skipped: number;
	base: string | null;
}

/** 列名をプロパティ名にする。空欄と重複には番号を付ける。 */
export function propertyNames(header: string[]): string[] {
	const seen = new Set<string>();
	return header.map((h, i) => {
		// eslint-disable-next-line no-control-regex -- 制御文字を取り除くため
		const base = h.replace(/[\u0000-\u001f]/g, " ").trim() || `列${i + 1}`;
		let name = base;
		for (let n = 2; seen.has(name.toLowerCase()); n++) name = `${base}_${n}`;
		seen.add(name.toLowerCase());
		return name;
	});
}

const quote = (s: string): string => JSON.stringify(s);

function yamlValue(c: { t: string; v: string | number | boolean | null; text: string }): string {
	if (c.v === null || c.v === "") return "";
	if ((c.t === "n" && typeof c.v === "number") || typeof c.v === "boolean") return String(c.v);
	if (c.t === "d" && /^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2})?)?$/.test(c.text)) return c.text.replace(" ", "T");
	return quote(c.text);
}

export function noteText(names: string[], row: RowTable["rows"][number], columns: number[]): string {
	return ["---", ...columns.map((c) => `${quote(names[c])}: ${yamlValue(row[c])}`.trimEnd()), "---", ""].join("\n");
}

export function baseText(folder: string, names: string[], columns: number[], view: string): string {
	return [
		"filters:", "  and:", `    - ${quote(`file.inFolder(${quote(folder)})`)}`, `    - ${quote('file.ext == "md"')}`,
		"views:", "  - type: table", `    name: ${quote(view)}`, "    order:", "      - file.name", ...columns.map((c) => `      - ${quote(`note.${names[c]}`)}`), "",
	].join("\n");
}

/** Excelの各行を1つのノートにし、Basesで一覧できるようにする。通常の変換とは独立した機能。 */
export async function rowsToNotes(app: App, table: RowTable, o: RowsOptions, signal: AbortSignal, progress: (done: number, total: number) => void): Promise<RowsResult> {
	const folder = safeFolder(o.folder);
	if (!folder) throw new Error("保存先フォルダを指定してください。");
	if (!table.rows.length) throw new Error("見出し行の下にデータがありません。");
	const tx = new Transaction(app);
	const names = propertyNames(table.header);
	const result: RowsResult = { created: 0, skipped: 0, base: null };
	const made = new Set<string>();
	try {
		for (const [i, row] of table.rows.entries()) {
			if (signal.aborted) throw new CancelledError();
			const title = o.titleColumn === null ? "" : row[o.titleColumn].text.trim();
			const base = safeName(title || `${o.sheet}_${String(i + 1).padStart(4, "0")}`);
			const path = join(folder, `${base}.md`);
			// 同じ表の中で名前が重なる行は、必ず別のノートにする
			if (findExisting(app, path) && !made.has(path.toLowerCase()) && o.existing === "skip") {
				result.skipped++;
				continue;
			}
			const free = uniquePath(app, folder, base, "md");
			await tx.write(free, noteText(names, row, o.columns));
			made.add(path.toLowerCase());
			made.add(free.toLowerCase());
			result.created++;
			if (i % 20 === 0) progress(i + 1, table.rows.length);
		}
		if (o.createBase) {
			result.base = uniquePath(app, folder, safeName(o.sheet), "base");
			await tx.write(result.base, baseText(folder, names, o.columns, o.sheet));
		}
		return result;
	} catch (e) {
		await tx.rollback();
		throw e;
	}
}

