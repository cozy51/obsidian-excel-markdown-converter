import { type App, Modal, Setting, type TFile } from "obsidian";
import { safeName } from "../vault/files";
import { type RowTable, propertyNames, rowsToNotes } from "../vault/rows-to-notes";
import type { Engine } from "../worker/client";
import { type CheckItem, ProgressModal, checkList, choice, folderSetting, notice, toggle } from "./common";

/** Excelの各行を1つのノートにする独立機能の画面。 */
export class RowsModal extends Modal {
	private readonly controller = new AbortController();
	private sheets: string[] = [];
	private sheet = "";
	private table: RowTable | null = null;
	private columns: CheckItem[] = [];
	private title = "0";
	private folder: string;
	private createBase = true;
	private existing: "skip" | "rename" = "skip";
	private bytes = new Uint8Array();

	constructor(app: App, private readonly engine: Engine, private readonly source: TFile) {
		super(app);
		const parent = source.parent && source.parent.path !== "/" ? `${source.parent.path}/` : "";
		this.folder = `${parent}${safeName(source.basename)}_ノート`;
	}

	onOpen(): void {
		this.modalEl.addClass("excel-md-modal");
		this.setTitle("Excelの1行を1つのノートに変換");
		this.contentEl.createEl("p", { text: `「${this.source.name}」を読み取っています` });
		void this.guard(async () => {
			this.bytes = new Uint8Array(await this.app.vault.readBinary(this.source));
			this.sheets = (await this.engine.call("inspectExcel", [this.bytes, this.source.extension.toLowerCase(), this.source.basename], this.controller.signal)).sheets.map((s) => s.name);
			await this.select(this.sheets[0]);
		});
	}

	private async guard(fn: () => Promise<void>): Promise<void> {
		try {
			await fn();
		} catch (e) {
			if (this.controller.signal.aborted) return;
			this.contentEl.empty();
			this.contentEl.createEl("p", { text: e instanceof Error ? e.message : String(e), cls: "excel-md-critical" });
		}
	}

	private async select(sheet: string): Promise<void> {
		this.sheet = sheet;
		this.table = await this.engine.call("readRows", [this.bytes, this.source.extension.toLowerCase(), this.source.basename, sheet], this.controller.signal);
		this.columns = propertyNames(this.table.header).map((label) => ({ label, detail: "", checked: true }));
		this.title = this.columns.length ? "0" : "";
		if (!this.controller.signal.aborted) this.render();
	}

	private render(): void {
		const el = this.contentEl;
		const rows = this.table?.rows.length ?? 0;
		el.empty();
		el.createEl("p", { text: "見出し行の列名をプロパティにして、1行につき1つのノートを作成します。元のExcelは変更しません。" });
		new Setting(el).setName("対象シート").setDesc(`データ ${rows} 行`).addDropdown((d) => {
			this.sheets.forEach((s, i) => d.addOption(String(i), s));
			d.setValue(String(this.sheets.indexOf(this.sheet))).onChange((v) => void this.guard(() => this.select(this.sheets[Number(v)])));
		});
		new Setting(el).setName("ノート名に使う列").addDropdown((d) => {
			d.addOption("", "シート名と連番");
			this.columns.forEach((c, i) => d.addOption(String(i), c.label));
			d.setValue(this.title).onChange((v) => (this.title = v));
		});
		folderSetting(this.app, el, "保存先フォルダ", "", this.folder, (v) => (this.folder = v));
		if (this.columns.length) checkList(el, "プロパティにする列", this.columns, () => {});
		toggle(el, "一覧用のBaseを作成する", "作成したノートを表で表示する .base ファイルを作ります。Obsidian 1.9以降で使えます。", this.createBase, (v) => (this.createBase = v));
		choice(el, "同名のノートがあるとき", "", { skip: "スキップする", rename: "別名で作成する" }, this.existing, (v) => (this.existing = v));
		new Setting(el).setClass("excel-md-buttons")
			.addButton((b) => b.setButtonText(`${rows} 件のノートを作成`).setCta().setDisabled(!rows).onClick(() => void this.submit()))
			.addButton((b) => b.setButtonText("キャンセル").onClick(() => this.close()));
	}

	private async submit(): Promise<void> {
		const table = this.table;
		if (!table) return;
		this.close();
		const p = new ProgressModal(this.app, table.rows.length);
		try {
			const r = await rowsToNotes(this.app, table, {
				sheet: this.sheet, folder: this.folder, titleColumn: this.title === "" ? null : Number(this.title), createBase: this.createBase, existing: this.existing,
				columns: this.columns.flatMap((c, i) => (c.checked ? [i] : [])),
			}, p.controller.signal, (done) => p.update("ノートを作成しています", done));
			p.finish();
			notice(`ノートを ${r.created} 件作成しました。${r.skipped ? `同名の ${r.skipped} 件はスキップしました。` : ""}`);
			if (r.base) void this.app.workspace.openLinkText(r.base, "", true);
		} catch (e) {
			p.finish();
			notice(`ノートを作成できませんでした。作成途中のノートは取り消しました。\n${e instanceof Error ? e.message : String(e)}`);
		}
	}

	onClose(): void {
		this.controller.abort();
		this.contentEl.empty();
	}
}
