import { type App, FuzzySuggestModal, Modal, Notice, Setting, type TFile, type TFolder, AbstractInputSuggest, TFile as File, TFolder as Folder } from "obsidian";
import type { Issue } from "../core/types";
import { ORIGINAL_LABELS, type OriginalAction } from "../settings";
import type { ConflictAnswer, Interaction } from "../vault/converter";
import { formatTime } from "../vault/report";

/** ボタンで答えを選ぶ確認画面。閉じた場合は fallback を返す。 */
export function ask<T>(app: App, title: string, body: (el: HTMLElement) => void, buttons: { label: string; value: T; cta?: boolean; warning?: boolean }[], fallback: T): Promise<T> {
	return new Promise((resolve) => {
		let result = fallback;
		class AskModal extends Modal {
			onOpen(): void {
				this.modalEl.addClass("excel-md-modal");
				this.setTitle(title);
				body(this.contentEl);
				const row = new Setting(this.contentEl).setClass("excel-md-buttons");
				for (const b of buttons) {
					row.addButton((x) => {
						x.setButtonText(b.label).onClick(() => {
							result = b.value;
							this.close();
						});
						if (b.cta) x.setCta();
						// setDestructive は 1.13 以降のため、対応する最小バージョンに合わせる
						if (b.warning) x.buttonEl.addClass("mod-warning");
					});
				}
			}
			onClose(): void {
				this.contentEl.empty();
				resolve(result);
			}
		}
		new AskModal(app).open();
	});
}

export function issueList(el: HTMLElement, issues: Issue[]): void {
	const ul = el.createEl("ul", { cls: "excel-md-issues" });
	for (const i of issues) ul.createEl("li", { text: i.message, cls: `excel-md-${i.level}` });
}

export function confirmDelete(app: App, files: TFile[]): Promise<boolean> {
	return ask(app, "元ファイルを完全に削除しますか", (el) => {
		el.createEl("p", { text: `変換に成功した後、次の ${files.length} 件を完全に削除します。削除したファイルは元に戻せません。` });
		const ul = el.createEl("ul", { cls: "excel-md-scroll" });
		for (const f of files) ul.createEl("li", { text: f.path });
		el.createEl("p", { text: "保持できない情報があるファイルは、削除せずに残します。" });
	}, [{ label: "変換して完全に削除", value: true, warning: true }, { label: "キャンセル", value: false }], false);
}

/** 変換中の確認を画面で行う。batch では「以降すべて同じ」を選べ、情報が失われるファイルは残す。 */
export function interaction(app: App, batch: boolean, progress: ProgressModal): Interaction {
	let always: ConflictAnswer | null = null;
	return {
		progress: (m) => progress.update(m),
		async conflict(source, path) {
			if (always) return always;
			let all = false;
			const a = await progress.during(() => ask<ConflictAnswer>(app, "同名のファイルがあります", (el) => {
				el.createEl("p", { text: `「${source.name}」の変換先「${path}」は既に存在します。` });
				const hit = app.vault.getAbstractFileByPath(path);
				if (hit instanceof File) el.createEl("p", { text: `既存ファイルの更新日時: ${formatTime(new Date(hit.stat.mtime))}`, cls: "setting-item-description" });
				if (batch) new Setting(el).setName("残りのファイルにも同じ方法を使う").addToggle((t) => t.onChange((v) => (all = v)));
			}, [{ label: "別名で保存", value: "rename", cta: true }, { label: "上書き", value: "overwrite", warning: true }, { label: batch ? "スキップ" : "変換しない", value: "skip" }, ...(batch ? [{ label: "一括変換を中止", value: "cancel" as const }] : [])], batch ? "skip" : "cancel"));
			if (all && a !== "cancel") always = a;
			return a;
		},
		acceptLoss(source, action: OriginalAction, issues) {
			if (batch) return Promise.resolve(false);
			return progress.during(() => ask(app, "変換先に保持できない情報があります", (el) => {
				el.createEl("p", { text: `「${source.name}」の次の情報は、変換後のファイルだけでは元に戻せません。` });
				issueList(el.createDiv({ cls: "excel-md-scroll" }), issues);
			}, [{ label: "元ファイルを残す", value: false, cta: true }, { label: `承知して${action === "backup" ? "バックアップへ移動" : ORIGINAL_LABELS[action].replace(/する$/, "")}`, value: true, warning: true }], false));
		},
	};
}

/** 進捗とキャンセルを表示する。短時間で終わる変換では表示しない。 */
export class ProgressModal extends Modal {
	readonly controller = new AbortController();
	private message = "準備しています";
	private done = 0;
	private finished = false;
	private shown = false;
	private hiding = false;
	private timer = 0;
	private textEl!: HTMLElement;
	private barEl!: HTMLProgressElement;

	constructor(app: App, private readonly total: number) {
		super(app);
		this.schedule();
	}

	private schedule(): void {
		this.timer = window.setTimeout(() => this.open(), 400);
	}

	/** 確認画面を表示している間は、進捗画面が上に重ならないように閉じておく。 */
	async during<T>(fn: () => Promise<T>): Promise<T> {
		this.hide();
		try {
			return await fn();
		} finally {
			if (!this.finished) this.schedule();
		}
	}

	private hide(): void {
		window.clearTimeout(this.timer);
		this.hiding = true;
		if (this.shown) this.close();
		this.hiding = false;
	}

	onOpen(): void {
		this.shown = true;
		this.modalEl.addClass("excel-md-modal");
		this.setTitle("変換しています");
		this.textEl = this.contentEl.createEl("p", { attr: { "aria-live": "polite" } });
		this.barEl = this.contentEl.createEl("progress", { cls: "excel-md-progress", attr: { "aria-label": "変換の進捗" } });
		if (this.total > 1) this.barEl.max = this.total;
		new Setting(this.contentEl).setClass("excel-md-buttons").addButton((b) => b.setButtonText("キャンセル").onClick(() => this.close()));
		this.render();
	}

	private render(): void {
		if (!this.shown) return;
		this.textEl.setText(this.total > 1 ? `${this.done} / ${this.total} 件: ${this.message}` : this.message);
		if (this.total > 1) this.barEl.value = this.done;
	}

	update(message: string, done = this.done): void {
		this.message = message;
		this.done = done;
		this.render();
	}

	finish(): void {
		this.finished = true;
		this.hide();
	}

	onClose(): void {
		this.shown = false;
		if (!this.hiding && !this.finished) this.controller.abort();
		this.contentEl.empty();
	}
}

export class PickModal<T extends TFile | TFolder> extends FuzzySuggestModal<T> {
	constructor(app: App, private readonly items: T[], placeholder: string, private readonly pick: (item: T) => void) {
		super(app);
		this.setPlaceholder(placeholder);
	}
	getItems(): T[] {
		return this.items;
	}
	getItemText(item: T): string {
		return item.path;
	}
	onChooseItem(item: T): void {
		this.pick(item);
	}
}

export class FolderSuggest extends AbstractInputSuggest<TFolder> {
	constructor(app: App, private readonly input: HTMLInputElement, private readonly change: (path: string) => void) {
		super(app, input);
	}
	protected getSuggestions(query: string): TFolder[] {
		const q = query.toLowerCase();
		return this.app.vault.getAllLoadedFiles().filter((f): f is TFolder => f instanceof Folder && f.path !== "/" && f.path.toLowerCase().includes(q)).slice(0, 50);
	}
	renderSuggestion(folder: TFolder, el: HTMLElement): void {
		el.setText(folder.path);
	}
	selectSuggestion(folder: TFolder): void {
		this.setValue(folder.path);
		this.change(folder.path);
		this.close();
	}
}

export function folderSetting(app: App, el: HTMLElement, name: string, desc: string, value: string, change: (v: string) => void, placeholder = ""): Setting {
	return new Setting(el).setName(name).setDesc(desc).addText((t) => {
		t.setPlaceholder(placeholder).setValue(value).onChange(change);
		new FolderSuggest(app, t.inputEl, change);
	});
}

export function toggle(el: HTMLElement, name: string, desc: string, value: boolean, change: (v: boolean) => void): Setting {
	const s = new Setting(el).setName(name).addToggle((t) => t.setValue(value).onChange(change));
	return desc ? s.setDesc(desc) : s;
}

export function choice<T extends string>(el: HTMLElement, name: string, desc: string, labels: Record<T, string>, value: T, change: (v: T) => void): Setting {
	const s = new Setting(el).setName(name).addDropdown((d) => d.addOptions(labels).setValue(value).onChange((v) => change(v as T)));
	return desc ? s.setDesc(desc) : s;
}

export interface CheckItem {
	label: string;
	detail: string;
	checked: boolean;
}

/** 全選択・全解除付きのチェックリスト。 */
export function checkList(el: HTMLElement, title: string, items: CheckItem[], change: () => void): { refresh(): void } {
	const boxes: HTMLInputElement[] = [];
	const head = new Setting(el).setName(title);
	const count = (): void => void head.setDesc(`${items.filter((i) => i.checked).length} / ${items.length} 件を選択`);
	const all = (v: boolean): void => {
		items.forEach((i) => (i.checked = v));
		boxes.forEach((b) => (b.checked = v));
		count();
		change();
	};
	head.addButton((b) => b.setButtonText("全選択").onClick(() => all(true))).addButton((b) => b.setButtonText("全解除").onClick(() => all(false)));
	const list = el.createDiv({ cls: "excel-md-list", attr: { role: "group", "aria-label": title } });
	const refresh = (): void => {
		list.empty();
		boxes.length = 0;
		for (const i of items) {
			const row = list.createEl("label", { cls: "excel-md-item" });
			const box = row.createEl("input", { type: "checkbox" });
			box.checked = i.checked;
			box.addEventListener("change", () => {
				i.checked = box.checked;
				count();
				change();
			});
			boxes.push(box);
			const t = row.createDiv({ cls: "excel-md-item-text" });
			t.createDiv({ text: i.label });
			if (i.detail) t.createDiv({ text: i.detail, cls: "setting-item-description" });
		}
		count();
	};
	refresh();
	return { refresh };
}

export const notice = (text: string | DocumentFragment, ms = 8000): Notice => new Notice(text, ms);
