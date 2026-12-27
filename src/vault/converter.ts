import { type App, TFile, normalizePath } from "obsidian";
import { EXCEL_EXTENSIONS } from "../core/extensions";
import { encodeUrl } from "../core/inline";
import { META_TOKEN } from "../core/tokens";
import type { ConversionStats, FidelityItem, ImageData, Issue } from "../core/types";
import type { OriginalAction, PluginSettings } from "../settings";
import { CancelledError, type Engine } from "../worker/client";
import { Transaction, findExisting, join, safeFolder, safeName, sameBytes, uniquePath } from "./files";
import { type LinkResult, countBacklinks, resolveLink, updateLinks } from "./links";

export type ConflictAnswer = "overwrite" | "skip" | "rename" | "cancel";

/** 変換の途中で利用者に確認する処理。一括変換やテストでは別の実装に差し替える。 */
export interface Interaction {
	conflict(source: TFile, path: string): Promise<ConflictAnswer>;
	/** 失われる情報がある状態で、元ファイルを移動してよいか */
	acceptLoss(source: TFile, action: OriginalAction, issues: Issue[]): Promise<boolean>;
	progress(message: string): void;
}

export interface Job {
	source: TFile;
	/** この変換だけに適用する設定 */
	settings: PluginSettings;
	/** 拡張子を除く変換先ファイル名 */
	name?: string;
	/** 変換先フォルダ（指定しなければ設定に従う） */
	folder?: string;
	original: OriginalAction;
	/** 完全削除について、利用者の明示的な確認を得たか */
	deleteConfirmed?: boolean;
	/** 同じ一括変換で既に作成したファイル（小文字）。上書きの対象にしない */
	reserved?: Set<string>;
}

export type JobStatus = "success" | "skipped" | "failed" | "cancelled";

export interface JobReport {
	direction: "excel-to-md" | "md-to-excel";
	source: string;
	outputs: string[];
	images: string[];
	meta: string | null;
	status: JobStatus;
	time: Date;
	stats: ConversionStats | null;
	fidelity: FidelityItem[];
	issues: Issue[];
	links: LinkResult | null;
	original: string;
	error: string | null;
}

export const isExcel = (f: { extension: string }): boolean => EXCEL_EXTENSIONS.has(f.extension.toLowerCase());
export const isMarkdown = (f: { extension: string }): boolean => f.extension.toLowerCase() === "md";

const errorText = (e: unknown): string => (e instanceof Error ? e.message : String(e));
const parentOf = (f: TFile): string => (f.parent && f.parent.path !== "/" ? f.parent.path : "");

/** 「./」で始まる指定は変換先のフォルダから、それ以外はVault直下から数える。 */
function folderFor(setting: string, outputFolder: string): string {
	return setting.trim().startsWith("./") ? safeFolder(join(outputFolder, setting.trim().slice(2))) : safeFolder(setting);
}

export function outputFolder(job: Pick<Job, "source" | "settings" | "folder">): string {
	if (job.folder !== undefined) return safeFolder(job.folder);
	return job.settings.outputFolder.trim() ? folderFor(job.settings.outputFolder, parentOf(job.source)) : parentOf(job.source);
}

/** 変換前に確認できる変換先のパス。シートごとの分割では、シート名が付く前の名前を返す。 */
export function plannedPath(job: Pick<Job, "source" | "settings" | "folder" | "name">): string {
	return join(outputFolder(job), `${safeName(job.name ?? job.source.basename)}.${isExcel(job.source) ? "md" : "xlsx"}`);
}

export class Converter {
	constructor(
		private readonly app: App,
		private readonly engine: Engine,
		private readonly now: () => Date = () => new Date(),
	) {}

	/** 1ファイルを変換する。失敗・中止したときは、作成・変更したファイルを元に戻す。例外は投げない。 */
	async run(job: Job, ui: Interaction, signal?: AbortSignal): Promise<JobReport> {
		const report: JobReport = {
			direction: isExcel(job.source) ? "excel-to-md" : "md-to-excel",
			source: job.source.path, outputs: [], images: [], meta: null, status: "success", time: this.now(),
			stats: null, fidelity: [], issues: [], links: null, original: "変更していません", error: null,
		};
		const tx = new Transaction(this.app);
		try {
			const mtime = job.source.stat.mtime;
			const done = report.direction === "excel-to-md" ? await this.toMarkdown(job, ui, tx, report, signal) : await this.toExcel(job, ui, tx, report, signal);
			if (!done) return { ...report, status: "skipped", stats: null, fidelity: [], issues: [], meta: null };
			check(signal);
			await this.finish(job, ui, tx, report, done, mtime, signal);
			for (const p of report.outputs) job.reserved?.add(p.toLowerCase());
			return report;
		} catch (e) {
			const failed = await tx.rollback();
			report.status = e instanceof CancelledError ? "cancelled" : "failed";
			report.error = errorText(e);
			report.outputs = [];
			report.images = [];
			report.meta = null;
			report.links = null;
			report.original = "変更していません";
			for (const f of failed) report.issues.push({ level: "critical", message: `取り消しの途中でエラーが発生しました: ${f}` });
			return report;
		}
	}

	/** 出力先を決める。利用者がスキップを選んだ場合は null。 */
	private async resolvePaths(job: Job, ui: Interaction, ext: string, suffixes: string[]): Promise<{ paths: string[]; base: string } | null> {
		const folder = outputFolder(job);
		const base = safeName(job.name ?? job.source.basename);
		const names = new Set<string>();
		const tails = suffixes.map((s) => {
			let tail = s && `_${safeName(s)}`;
			for (let i = 2; names.has(tail.toLowerCase()); i++) tail = `_${safeName(s)}_${i}`;
			names.add(tail.toLowerCase());
			return tail;
		});
		const at = (n: number): string[] => tails.map((t) => normalizePath(join(folder, `${base}${n === 1 ? "" : `_${n}`}${t}.${ext}`)));
		const reserved = (p: string): boolean => job.reserved?.has(p.toLowerCase()) ?? false;
		const taken = (p: string): boolean => reserved(p) || findExisting(this.app, p) !== null;
		const first = at(1);
		const hit = first.find(taken);
		if (!hit) return { paths: first, base };
		const answer: ConflictAnswer = first.some(reserved) ? "rename" : job.settings.conflict === "ask" ? await ui.conflict(job.source, hit) : job.settings.conflict;
		if (answer === "cancel") throw new CancelledError();
		if (answer === "skip") return null;
		if (answer === "overwrite") return { paths: first, base };
		for (let n = 2; ; n++) {
			const paths = at(n);
			if (!paths.some(taken)) return { paths, base: `${base}_${n}` };
		}
	}

	private async toMarkdown(job: Job, ui: Interaction, tx: Transaction, report: JobReport, signal?: AbortSignal): Promise<Written | null> {
		const { source, settings } = job;
		ui.progress("Excelを読み取っています");
		const bytes = new Uint8Array(await this.app.vault.readBinary(source));
		const out = await this.engine.call("excelToMarkdown", [bytes, source.extension.toLowerCase(), source.basename, settings.excelToMd, report.time.toISOString()], signal);
		report.stats = out.stats;
		report.issues.push(...out.issues);
		report.fidelity = out.fidelity;

		const target = await this.resolvePaths(job, ui, "md", out.files.map((f) => (f.sheet === null ? "" : `${f.number}_${f.sheet}`)));
		if (!target) return null;
		check(signal);
		const folder = outputFolder(job);
		ui.progress("画像と補助メタデータを保存しています");
		const place = new Map<string, string>();
		const imageFolder = folderFor(settings.imageFolder, folder);
		for (const i of out.images) {
			check(signal);
			const path = await this.saveImage(tx, imageFolder, `${safeName(source.basename)}_${safeName(i.sheet)}_${String(i.seq).padStart(2, "0")}`, i.ext, i.bytes);
			place.set(i.token, path);
			report.images.push(path);
		}
		if (out.meta !== null) {
			const hit = findExisting(this.app, target.paths[0]);
			const old = hit instanceof TFile ? this.metaOf(hit) : null;
			report.meta = old?.path ?? uniquePath(this.app, folderFor(settings.metaFolder, folder), target.base, "excel.json");
			let json = out.meta;
			for (const [token, path] of place) json = json.split(token).join(JSON.stringify(path).slice(1, -1));
			await this.save(tx, report.meta, json);
		}
		ui.progress("Markdownを保存しています");
		const files: TFile[] = [];
		for (const [i, f] of out.files.entries()) {
			let text = f.text.split(META_TOKEN).join(report.meta ?? "");
			for (const [token, path] of place) {
				if (settings.imageLink === "markdown") text = text.split(`![[${token}]]`).join(`![](${encodeUrl(path)})`);
				text = text.split(token).join(path);
			}
			files.push(await this.save(tx, target.paths[i], text));
		}
		report.outputs = files.map((f) => f.path);
		return { targets: files.map((file, i) => ({ file, headings: files.length === 1 ? out.headings : [out.files[i].sheet ?? ""] })) };
	}

	private async toExcel(job: Job, ui: Interaction, tx: Transaction, report: JobReport, signal?: AbortSignal): Promise<Written | null> {
		const { source, settings } = job;
		ui.progress("Markdownを読み取っています");
		const text = await this.app.vault.read(source);
		const info = await this.engine.call("inspectMarkdown", [text], signal);
		const images = new Map<string, ImageData>();
		if (settings.mdToExcel.restoreImages) {
			for (const link of info.images) {
				const f = resolveLink(this.app, link, source.path);
				if (f) images.set(link, { ext: f.extension.toLowerCase().replace(/^jpg$/, "jpeg"), bytes: new Uint8Array(await this.app.vault.readBinary(f)), file: f.path });
			}
		}
		let meta: string | null = null;
		if (info.metaLink) {
			const f = resolveLink(this.app, info.metaLink, source.path);
			if (f) {
				meta = await this.app.vault.read(f);
				report.meta = f.path;
			} else report.issues.push({ level: "critical", message: `補助メタデータ「${info.metaLink}」が見つかりません。Excel固有の書式などは復元できません。` });
		}
		ui.progress("Excelを作成しています");
		const out = await this.engine.call("markdownToExcel", [text, source.basename, meta, images, settings.mdToExcel], signal);
		report.stats = out.stats;
		report.issues.push(...out.issues);
		report.fidelity = out.fidelity;
		const target = await this.resolvePaths(job, ui, "xlsx", [""]);
		if (!target) return null;
		check(signal);
		ui.progress("Excelを保存しています");
		const existing = findExisting(this.app, target.paths[0]);
		if (existing instanceof TFile) {
			// Excelには Obsidian のファイル復元機能が働かないため、上書き前の内容を残しておく
			const path = uniquePath(this.app, safeFolder(settings.backupFolder), existing.basename, existing.extension);
			await tx.write(path, new Uint8Array(await this.app.vault.readBinary(existing)));
			report.issues.push({ level: "info", message: `上書き前のExcelを保存しました: ${path}` });
		}
		const file = await this.save(tx, target.paths[0], out.bytes);
		report.outputs = [file.path];
		return { targets: [{ file, headings: [] }] };
	}

	private metaOf(file: TFile): TFile | null {
		const link = this.app.metadataCache.getFileCache(file)?.frontmatterLinks?.find((l) => l.key === "excel-meta");
		return link ? resolveLink(this.app, link.link, file.path) : null;
	}

	private async saveImage(tx: Transaction, folder: string, base: string, ext: string, bytes: Uint8Array): Promise<string> {
		const hit = findExisting(this.app, normalizePath(join(folder, `${base}.${ext}`)));
		if (hit instanceof TFile && sameBytes(await this.app.vault.readBinary(hit), bytes)) return hit.path;
		const path = uniquePath(this.app, folder, base, ext);
		await this.save(tx, path, bytes);
		return path;
	}

	/** 保存した内容を読み直し、欠けずに書き込めたことを確かめる。 */
	private async save(tx: Transaction, path: string, data: string | Uint8Array): Promise<TFile> {
		const file = await tx.write(path, data);
		const ok = typeof data === "string" ? (await this.app.vault.read(file)) === data : sameBytes(await this.app.vault.readBinary(file), data);
		if (!ok) throw new Error(`保存した内容を確認できませんでした: ${path}`);
		return file;
	}

	/** 変換先がそろった後の処理。リンクを更新し、問題がない場合だけ元ファイルを移動・削除する。 */
	private async finish(job: Job, ui: Interaction, tx: Transaction, report: JobReport, done: Written, mtime: number, signal?: AbortSignal): Promise<void> {
		const { source, settings } = job;
		let action = job.original;
		const keep = (reason: string): void => {
			action = "keep";
			report.original = `残しました（${reason}）`;
			report.issues.push({ level: "warn", message: `元ファイルを残しました: ${reason}` });
		};
		if (action === "keep") report.original = "残しました";
		if (action === "delete" && !job.deleteConfirmed) keep("完全削除の確認が行われていないため");
		if (action !== "keep") {
			if (settings.links === "never") {
				const n = countBacklinks(this.app, source);
				if (n) report.issues.push({ level: "critical", message: `リンクを更新しない設定のため、${n} 件のファイルにあるリンクが切れます。` });
			}
			const critical = report.issues.filter((i) => i.level === "critical");
			if (critical.length) {
				if (action === "delete") keep("保持できない情報があるため、完全削除は行いません");
				else if (!(await ui.acceptLoss(source, action, critical))) keep("保持できない情報があるため");
			}
		}
		check(signal);
		if (settings.links === "always" || (settings.links === "replace" && action !== "keep")) {
			ui.progress("リンクを更新しています");
			await this.waitForIndex(done.targets.map((t) => t.file));
			report.links = await updateLinks(this.app, tx, source, done.targets, report.issues);
			if (report.links.unresolved && action !== "keep") keep(`更新できないリンクが ${report.links.unresolved} 件あるため`);
		}
		if (action === "keep") return;
		check(signal);
		if (source.stat.mtime !== mtime) return keep("変換中に元ファイルが変更されたため");
		if (action === "backup") {
			const path = uniquePath(this.app, safeFolder(settings.backupFolder), source.basename, source.extension);
			await tx.move(source, path);
			report.original = `バックアップしました: ${path}`;
		} else if (action === "trash") {
			// 「削除したファイル」の設定が完全削除でも、必ずゴミ箱へ移す
			await this.app.vault.trash(source, true);
			report.original = "ゴミ箱へ移動しました";
		} else {
			await this.app.vault.delete(source);
			report.original = "完全に削除しました";
		}
	}

	/** 作成したばかりのファイルが、Obsidianのリンク解決の対象になるまで待つ。 */
	private async waitForIndex(files: TFile[]): Promise<void> {
		for (let i = 0; i < 60; i++) {
			if (files.every((f) => this.app.metadataCache.getFirstLinkpathDest(f.path, "") === f)) return;
			await new Promise((r) => window.setTimeout(r, 50));
		}
	}
}

interface Written {
	targets: { file: TFile; headings: string[] }[];
}

function check(signal?: AbortSignal): void {
	if (signal?.aborted) throw new CancelledError();
}

/** 複数ファイルを順番に変換する。1件が失敗しても残りを続ける。 */
export async function runBatch(converter: Converter, jobs: Job[], ui: Interaction, signal: AbortSignal, onDone: (done: number, report: JobReport) => void): Promise<JobReport[]> {
	const reports: JobReport[] = [];
	const reserved = new Set<string>();
	for (const job of jobs) {
		if (signal.aborted) break;
		const r = await converter.run({ ...job, reserved }, ui, signal);
		reports.push(r);
		onDone(reports.length, r);
	}
	return reports;
}
