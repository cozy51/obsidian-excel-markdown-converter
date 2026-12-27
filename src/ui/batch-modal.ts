import { type App, Modal, Setting, TFile, TFolder } from "obsidian";
import { CONFLICT_LABELS, LINK_LABELS, ORIGINAL_LABELS, type OriginalAction, type PluginSettings } from "../settings";
import { type Job, isExcel, isMarkdown, plannedPath } from "../vault/converter";
import { findExisting } from "../vault/files";
import { type CheckItem, checkList, choice, folderSetting, toggle } from "./common";
import { excelToMdOptions, mdToExcelOptions } from "./options";

export type BatchKind = "excel" | "markdown";

export function collect(folder: TFolder, kind: BatchKind, recursive: boolean): TFile[] {
	const out: TFile[] = [];
	const walk = (f: TFolder): void => {
		for (const c of f.children) {
			if (c instanceof TFile) {
				if (kind === "excel" ? isExcel(c) && !c.name.startsWith("~$") : isMarkdown(c)) out.push(c);
			} else if (c instanceof TFolder && recursive) walk(c);
		}
	};
	walk(folder);
	return out.sort((a, b) => a.path.localeCompare(b.path, "ja"));
}

/** 複数ファイルの一覧・選択・変換先の確認を行う画面。 */
export class BatchModal extends Modal {
	private files: TFile[] = [];
	private items: CheckItem[] = [];
	private original: OriginalAction;
	private startEl: HTMLButtonElement | null = null;
	private list: { refresh(): void } | null = null;

	constructor(app: App, private readonly target: TFolder | TFile[], private readonly kind: BatchKind, private readonly settings: PluginSettings, private readonly start: (jobs: Job[]) => void) {
		super(app);
		this.original = settings.original;
	}

	onOpen(): void {
		this.modalEl.addClass("excel-md-modal");
		this.setTitle(this.kind === "excel" ? "ExcelをMarkdownへ一括変換" : "MarkdownをExcelへ一括変換");
		this.scan();
		this.render();
	}

	private scan(): void {
		this.files = this.target instanceof TFolder ? collect(this.target, this.kind, this.settings.recursive) : this.target;
		this.items = this.files.map((f) => ({ label: f.path, detail: "", checked: true }));
	}

	private preview(): void {
		const seen = new Set<string>();
		this.files.forEach((f, i) => {
			try {
				const path = plannedPath({ source: f, settings: this.settings });
				const split = this.kind === "excel" && this.settings.excelToMd.layout === "split";
				const taken = !split && (findExisting(this.app, path) || seen.has(path.toLowerCase()));
				seen.add(path.toLowerCase());
				this.items[i].detail = split ? `変換先: ${path.replace(/\.md$/, "")}_01_シート名.md` : `変換先: ${path}${taken ? "（同名あり）" : ""}`;
			} catch (e) {
				this.items[i].detail = e instanceof Error ? e.message : String(e);
			}
		});
	}

	private render(): void {
		const el = this.contentEl;
		const s = this.settings;
		el.empty();
		if (this.target instanceof TFolder) {
			new Setting(el).setName("対象フォルダ").setDesc(this.target.path);
			toggle(el, "サブフォルダも含める", "", s.recursive, (v) => {
				s.recursive = v;
				this.scan();
				this.render();
			});
		}
		if (!this.files.length) {
			el.createEl("p", { text: "変換できるファイルがありません。" });
			return;
		}
		this.preview();
		const update = (): void => {
			if (this.startEl) this.startEl.disabled = !this.items.some((i) => i.checked);
		};
		this.list = checkList(el, "変換するファイル", this.items, update);
		const changed = (): void => {
			this.preview();
			this.list?.refresh();
		};
		folderSetting(this.app, el, "保存先フォルダ", "空欄にすると、それぞれの変換元と同じフォルダに保存します。", s.outputFolder, (v) => {
			s.outputFolder = v;
			changed();
		}, "変換元と同じ");
		if (this.kind === "excel") excelToMdOptions(el, s, changed, false);
		else mdToExcelOptions(el, s, changed, false);
		choice(el, "同名のファイルがあるとき", "", CONFLICT_LABELS, s.conflict, (v) => (s.conflict = v));
		choice(el, "元ファイルの処理", "保持できない情報があるファイルは、どの処理を選んでも残します。", ORIGINAL_LABELS, this.original, (v) => (this.original = v));
		choice(el, "リンクの更新", "", LINK_LABELS, s.links, (v) => (s.links = v));
		new Setting(el).setClass("excel-md-buttons")
			.addButton((b) => {
				this.startEl = b.buttonEl;
				b.setButtonText("一括変換").setCta().onClick(() => {
					const jobs = this.files.filter((_, i) => this.items[i].checked).map((source): Job => ({ source, settings: s, original: this.original }));
					this.close();
					this.start(jobs);
				});
			})
			.addButton((b) => b.setButtonText("キャンセル").onClick(() => this.close()));
		update();
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
