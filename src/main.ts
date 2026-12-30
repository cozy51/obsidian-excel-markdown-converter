import { type Menu, Platform, Plugin, type TAbstractFile, TFile, TFolder } from "obsidian";
import workerSource from "worker:engine";
import { ClipboardFeature } from "./clipboard/feature";
import { type OriginalAction, type PluginSettings, REPLACE_LABELS, mergeSettings } from "./settings";
import { BatchModal, type BatchKind, collect } from "./ui/batch-modal";
import { PickModal, ProgressModal, confirmDelete, interaction, notice } from "./ui/common";
import { ConvertModal } from "./ui/convert-modal";
import { ReportModal } from "./ui/report-modal";
import { RowsModal } from "./ui/rows-modal";
import { SettingsTab } from "./ui/settings-tab";
import { Converter, type Job, type JobReport, isExcel, isMarkdown, runBatch } from "./vault/converter";
import { hasProblem, saveReport, summaryLine } from "./vault/report";
import { WorkerEngine } from "./worker/client";

type Mode = "convert" | "replace" | "select" | "direct";

export default class ExcelMarkdownPlugin extends Plugin {
	settings: PluginSettings = mergeSettings(null);
	private engine!: WorkerEngine;
	private converter!: Converter;
	private running = false;
	private last: JobReport[] = [];

	async onload(): Promise<void> {
		this.settings = mergeSettings((await this.loadData()) as Partial<PluginSettings> | null);
		this.engine = new WorkerEngine(workerSource);
		this.converter = new Converter(this.app, this.engine);
		this.addSettingTab(new SettingsTab(this.app, this));
		new ClipboardFeature(this).register();
		// ファイル変換はデスクトップ版だけで提供する
		if (Platform.isMobile) return;
		this.registerEvent(this.app.workspace.on("file-menu", (menu, file) => this.fileMenu(menu, file)));
		this.registerEvent(this.app.workspace.on("files-menu", (menu, files) => this.filesMenu(menu, files)));
		this.addCommands();
	}

	onunload(): void {
		this.engine.dispose();
	}

	async saveSettings(): Promise<void> {
		await this.saveData(this.settings);
	}

	private item(menu: Menu, title: string, icon: string, run: () => void): void {
		menu.addItem((i) => i.setSection("excel-markdown-converter").setTitle(title).setIcon(icon).onClick(run));
	}

	private fileMenu(menu: Menu, file: TAbstractFile): void {
		if (file instanceof TFolder) {
			this.item(menu, "フォルダ内のExcelをMarkdownに一括変換", "files", () => this.batch(file, "excel"));
			this.item(menu, "フォルダ内のMarkdownをExcelに一括変換", "files", () => this.batch(file, "markdown"));
		} else if (file instanceof TFile && isExcel(file)) {
			this.item(menu, "ExcelをMarkdownに変換", "file-text", () => this.convert(file, "convert"));
			this.item(menu, `ExcelをMarkdownに変換し、元のExcelを${REPLACE_LABELS[this.settings.replaceAction]}`, "replace", () => this.convert(file, "replace"));
			this.item(menu, "Excelのシートを選んでMarkdownに変換", "list-checks", () => this.convert(file, "select"));
		} else if (file instanceof TFile && isMarkdown(file)) {
			this.item(menu, "MarkdownをExcelに変換", "table", () => this.convert(file, "convert"));
			this.item(menu, `MarkdownをExcelに変換し、元のMarkdownを${REPLACE_LABELS[this.settings.replaceAction]}`, "replace", () => this.convert(file, "replace"));
			this.item(menu, "Markdownの表を選んでExcelに変換", "list-checks", () => this.convert(file, "select"));
		}
	}

	private filesMenu(menu: Menu, files: TAbstractFile[]): void {
		const pick = (kind: BatchKind): TFile[] => [...new Set(files.flatMap((f) => (f instanceof TFolder ? collect(f, kind, true) : f instanceof TFile && (kind === "excel" ? isExcel(f) : isMarkdown(f)) ? [f] : [])))];
		const excel = pick("excel");
		const md = pick("markdown");
		if (excel.length) this.item(menu, `Excel ${excel.length} 件をMarkdownに変換`, "files", () => this.batch(excel, "excel"));
		if (md.length) this.item(menu, `Markdown ${md.length} 件をExcelに変換`, "files", () => this.batch(md, "markdown"));
	}

	private addCommands(): void {
		const excel = (id: string, name: string, icon: string, run: (f: TFile) => void): void => void this.addCommand({
			id, name, icon,
			callback: () => {
				const active = this.app.workspace.getActiveFile();
				if (active && isExcel(active)) return run(active);
				this.pickExcel(run);
			},
		});
		const note = (id: string, name: string, icon: string, run: (f: TFile) => void): void => void this.addCommand({
			id, name, icon,
			checkCallback: (checking) => {
				const f = this.app.workspace.getActiveFile();
				if (!f || !isMarkdown(f)) return false;
				if (!checking) run(f);
				return true;
			},
		});
		const folder = (id: string, name: string, kind: BatchKind): void => void this.addCommand({
			id, name, icon: "files",
			callback: () => new PickModal(this.app, this.app.vault.getAllLoadedFiles().filter((f): f is TFolder => f instanceof TFolder), "フォルダを選択してください", (f) => this.batch(f, kind)).open(),
		});
		excel("excel-to-markdown", "ExcelをMarkdownに変換", "file-text", (f) => this.convert(f, "convert"));
		excel("excel-to-markdown-replace", "ExcelをMarkdownに変換し、元のExcelを置き換え", "replace", (f) => this.convert(f, "replace"));
		excel("excel-select-sheets", "Excelのシートを選んでMarkdownに変換", "list-checks", (f) => this.convert(f, "select"));
		excel("excel-to-markdown-direct", "ExcelをMarkdownに変換（確認画面なし）", "zap", (f) => this.convert(f, "direct"));
		note("markdown-to-excel", "現在のノートをExcelに変換", "table", (f) => this.convert(f, "convert"));
		note("markdown-to-excel-replace", "現在のノートをExcelに変換し、元のノートを置き換え", "replace", (f) => this.convert(f, "replace"));
		note("markdown-select-tables", "現在のノートの表を選んでExcelに変換", "list-checks", (f) => this.convert(f, "select"));
		note("markdown-to-excel-direct", "現在のノートをExcelに変換（確認画面なし）", "zap", (f) => this.convert(f, "direct"));
		folder("batch-excel", "フォルダ内のExcelをMarkdownに一括変換", "excel");
		folder("batch-markdown", "フォルダ内のMarkdownをExcelに一括変換", "markdown");
		excel("rows-to-notes", "Excelの1行を1つのノートに変換", "database", (f) => this.openRows(f));
		this.addCommand({
			id: "show-report", name: "直前の変換結果を表示", icon: "clipboard-list",
			checkCallback: (checking) => {
				if (!this.last.length) return false;
				if (!checking) this.showReport();
				return true;
			},
		});
	}

	private pickExcel(run: (f: TFile) => void): void {
		const files = collect(this.app.vault.getRoot(), "excel", true);
		if (!files.length) return void notice("Vault内にExcelファイルがありません。");
		new PickModal(this.app, files, "Excelファイルを選択してください", run).open();
	}

	private openRows(file: TFile): void {
		new RowsModal(this.app, this.engine, file).open();
	}

	/** 設定画面から、行をノートにする機能を開く。 */
	rowsToNotes(): void {
		this.pickExcel((f) => this.openRows(f));
	}

	private showReport(): void {
		new ReportModal(this.app, this.last, this.settings).open();
	}

	private convert(file: TFile, mode: Mode): void {
		const settings = mergeSettings(structuredClone(this.settings));
		const original: OriginalAction = mode === "replace" ? settings.replaceAction : settings.original;
		if (mode === "select" || (settings.confirm && mode !== "direct")) new ConvertModal(this.app, this.engine, file, settings, original, (job) => void this.execute([job], false)).open();
		else void this.execute([{ source: file, settings, original }], false);
	}

	private batch(target: TFolder | TFile[], kind: BatchKind): void {
		new BatchModal(this.app, target, kind, mergeSettings(structuredClone(this.settings)), (jobs) => void this.execute(jobs, true)).open();
	}

	private async execute(jobs: Job[], batch: boolean): Promise<void> {
		if (this.running) return void notice("別の変換を実行しています。終わってからもう一度実行してください。");
		this.running = true;
		let progress: ProgressModal | null = null;
		try {
			const deletes = jobs.filter((j) => j.original === "delete");
			if (deletes.length) {
				if (!(await confirmDelete(this.app, deletes.map((j) => j.source)))) return void notice("変換をキャンセルしました。元のファイルは変更していません。");
				deletes.forEach((j) => (j.deleteConfirmed = true));
			}
			const p = (progress = new ProgressModal(this.app, jobs.length));
			const ui = interaction(this.app, batch, p);
			const reports = await runBatch(this.converter, jobs, ui, p.controller.signal, (done) => p.update("変換しています", done));
			p.finish();
			this.last = reports;
			await this.report(reports, batch);
		} catch (e) {
			notice(`変換中に予期しないエラーが発生しました。\n${e instanceof Error ? e.message : String(e)}`, 0);
		} finally {
			progress?.finish();
			this.running = false;
		}
	}

	private async report(reports: JobReport[], batch: boolean): Promise<void> {
		if (!reports.length) return void notice("変換をキャンセルしました。");
		const problem = reports.some(hasProblem);
		let saved = "";
		const policy = this.settings.saveReport;
		if (policy === "always" || (policy === "issues" && problem)) {
			try {
				saved = `\nレポート: ${(await saveReport(this.app, this.settings, reports)).path}`;
			} catch (e) {
				saved = `\nレポートを保存できませんでした: ${e instanceof Error ? e.message : String(e)}`;
			}
		}
		if (batch) this.showReport();
		if (!this.settings.notify && !reports.some((r) => r.status === "failed")) return;
		const text = summaryLine(reports) + saved;
		const message = createFragment((f) => {
			f.createSpan({ text });
			if (!batch) f.createEl("button", { text: "詳細を表示", cls: "excel-md-notice-button" }).addEventListener("click", () => this.showReport());
		});
		notice(message, problem ? 15000 : 6000);
	}
}
