import { type App, Modal, Setting, type TFile } from "obsidian";
import { type Issue, lightPlan } from "../core/types";
import { LINK_LABELS, ORIGINAL_LABELS, type OriginalAction, type PluginSettings } from "../settings";
import { type Job, isExcel, outputFolder, plannedPath } from "../vault/converter";
import { findExisting } from "../vault/files";
import { countBacklinks } from "../vault/links";
import type { Engine } from "../worker/client";
import { type CheckItem, checkList, choice, folderSetting, issueList } from "./common";
import { excelToMdOptions, mdToExcelOptions } from "./options";

/** 1ファイルの変換内容を確認・変更する画面。ここでの変更は今回の変換だけに使う。 */
export class ConvertModal extends Modal {
	private items: CheckItem[] = [];
	private names: string[] = [];
	private sizes: { cells: number; lightCells: number }[] = [];
	private issues: Issue[] = [];
	private failed = false;
	private startEl: HTMLButtonElement | null = null;
	private statusEl: HTMLElement | null = null;
	private readonly controller = new AbortController();
	private readonly job: Job;

	constructor(app: App, private readonly engine: Engine, private readonly source: TFile, settings: PluginSettings, original: OriginalAction, private readonly start: (job: Job) => void) {
		super(app);
		this.job = { source, settings, original, name: source.basename };
		this.job.folder = outputFolder(this.job);
	}

	onOpen(): void {
		this.modalEl.addClass("excel-md-modal");
		this.setTitle(isExcel(this.source) ? "ExcelをMarkdownに変換" : "MarkdownをExcelに変換");
		this.contentEl.createEl("p", { text: `「${this.source.name}」を読み取っています` });
		void this.load();
	}

	private async load(): Promise<void> {
		try {
			if (isExcel(this.source)) {
				const bytes = new Uint8Array(await this.app.vault.readBinary(this.source));
				const r = await this.engine.call("inspectExcel", [bytes, this.source.extension.toLowerCase(), this.source.basename, this.job.settings.excelToMd], this.controller.signal);
				this.issues = r.issues;
				this.names = r.sheets.map((s) => s.name);
				this.sizes = r.sheets;
				this.items = r.sheets.map((s) => ({ label: s.name, detail: `${s.hidden ? "非表示、" : ""}${s.rows} 行、${s.cols} 列、数式 ${s.formulas} 件、画像 ${s.images} 件`, checked: !s.hidden || this.job.settings.excelToMd.includeHiddenSheets }));
			} else {
				const r = await this.engine.call("inspectMarkdown", [await this.app.vault.read(this.source)], this.controller.signal);
				this.items = r.tables.map((t) => ({ label: t.heading || "見出しなし", detail: `${t.rows} 行、${t.cols} 列: ${t.preview}`, checked: true }));
				if (r.hasFrontmatter) this.issues.push({ level: "critical", message: "ノートのプロパティはExcelに出力されません。" });
				this.issues.push({ level: "info", message: r.metaLink ? "補助メタデータを使って、元のExcelの数式・書式を復元します。" : "補助メタデータがないため、新しい書式で作成します。" });
				if (this.items.length === 0) this.issues.push({ level: "warn", message: "表がありません。説明文だけを出力します。" });
			}
		} catch (e) {
			if (this.controller.signal.aborted) return;
			this.failed = true;
			this.contentEl.empty();
			this.contentEl.createEl("p", { text: "ファイルを読み取れませんでした。" });
			this.contentEl.createEl("p", { text: e instanceof Error ? e.message : String(e), cls: "excel-md-critical" });
			return;
		}
		if (!this.controller.signal.aborted) this.render();
	}

	private render(): void {
		const el = this.contentEl;
		const { job } = this;
		const s = job.settings;
		const excel = isExcel(this.source);
		el.empty();
		const update = (): void => this.update();
		new Setting(el).setName("変換元").setDesc(this.source.path);
		new Setting(el).setName("変換先のファイル名").setDesc(excel ? "拡張子 .md は自動で付きます。" : "拡張子 .xlsx は自動で付きます。").addText((t) => {
			t.setValue(job.name ?? "").onChange((v) => {
				job.name = v;
				update();
			});
			t.inputEl.addEventListener("keydown", (e) => {
				if (e.key === "Enter" && !e.isComposing) this.submit();
			});
		});
		folderSetting(this.app, el, "保存先フォルダ", "空欄はVault直下です。", job.folder ?? "", (v) => {
			job.folder = v;
			update();
		});
		this.statusEl = el.createEl("p", { cls: "setting-item-description", attr: { "aria-live": "polite" } });
		if (this.items.length) checkList(el, excel ? "対象シート" : "対象テーブル", this.items, update);
		if (excel) excelToMdOptions(el, s, update, false);
		else mdToExcelOptions(el, s, update, false);
		choice(el, "元ファイルの処理", "", ORIGINAL_LABELS, job.original, (v) => {
			job.original = v;
			update();
		});
		const n = countBacklinks(this.app, this.source);
		choice(el, "リンクの更新", `このファイルへのリンクがあるノート: ${n} 件`, LINK_LABELS, s.links, (v) => (s.links = v));
		if (this.issues.length) {
			new Setting(el).setName("変換前の確認事項").setHeading();
			issueList(el, [...this.issues].sort((a, b) => rank(a) - rank(b)));
		}
		new Setting(el).setClass("excel-md-buttons")
			.addButton((b) => {
				this.startEl = b.buttonEl;
				b.setButtonText("変換").setCta().onClick(() => this.submit());
			})
			.addButton((b) => b.setButtonText("キャンセル").onClick(() => this.close()));
		update();
	}

	private update(): void {
		let text: string;
		let ok = true;
		try {
			const path = plannedPath(this.job);
			const o = this.job.settings.excelToMd;
			const chosen = this.sizes.filter((_, i) => this.items[i].checked);
			const large = lightPlan(chosen, o.lightenLarge).split;
			const split = isExcel(this.source) && (o.layout === "split" || large);
			const exists = !split && findExisting(this.app, path);
			text = split ? `変換先: ${path.replace(/\.md$/, "")}_01_シート名.md${large ? "（表が大きいため、シートごとに分割します）" : ""}` : `変換先: ${path}${exists ? "（同名のファイルがあります）" : ""}`;
		} catch (e) {
			text = e instanceof Error ? e.message : String(e);
			ok = false;
		}
		if (this.items.length && !this.items.some((i) => i.checked)) ok = false;
		this.statusEl?.setText(text);
		if (this.startEl) this.startEl.disabled = !ok;
	}

	private submit(): void {
		if (this.failed || this.startEl?.disabled) return;
		const { job } = this;
		const all = this.items.every((i) => i.checked);
		if (isExcel(this.source)) {
			const names = this.names.filter((_, i) => this.items[i].checked);
			job.settings.excelToMd.sheets = all ? null : names;
			// 非表示シートを明示的に選んだ場合は出力する
			if (this.items.some((i) => i.checked && i.detail.startsWith("非表示"))) job.settings.excelToMd.includeHiddenSheets = true;
		} else job.settings.mdToExcel.tables = all ? null : this.items.flatMap((x, i) => (x.checked ? [i] : []));
		this.close();
		this.start(job);
	}

	onClose(): void {
		this.controller.abort();
		this.contentEl.empty();
	}
}

const rank = (i: Issue): number => ({ critical: 0, warn: 1, info: 2 })[i.level];
