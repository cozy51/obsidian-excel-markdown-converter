/** クリップボード変換を、貼り付け・右クリックメニュー・コマンドにつなぐ。 */
import type { Editor, EventRef, Menu, Plugin } from "obsidian";
import type { PluginSettings } from "../settings";
import { notice } from "../ui/common";
import { readClipboard, writeClipboard } from "./access";
import { TABLE_WIDGET, insertPlace, insertTable, selectedTables } from "./editor";
import { tablesToClipboard } from "./to-excel";
import { type Grid, type TableOptions, detectTable, gridToMarkdown, readTables } from "./to-markdown";
import { hasMarkdownTable } from "../core/table-scan";

type Host = Plugin & { settings: PluginSettings };

const PASTE = "Markdown表として貼り付け";
const COPY = "Excel用の表としてコピー";
/** これより大きい表は、Obsidianの表示が重くなることがある（ファイル変換の「大きいブック」と同じ目安） */
const LARGE_CELLS = 5000;

export class ClipboardFeature {
	constructor(private readonly plugin: Host) {}

	register(): void {
		const { workspace } = this.plugin.app;
		const listen = (ref: EventRef): void => this.plugin.registerEvent(ref);
		listen(workspace.on("editor-paste", (evt, editor) => this.onPaste(evt, editor)));
		listen(workspace.on("editor-menu", (menu, editor) => this.onMenu(menu, editor)));
		this.plugin.addCommand({
			id: "paste-as-markdown-table", name: PASTE, icon: "clipboard-paste",
			editorCheckCallback: (checking, editor) => {
				if (!this.settings.enabled) return false;
				if (!checking) void this.paste(editor);
				return true;
			},
		});
		this.plugin.addCommand({
			id: "copy-table-for-excel", name: COPY, icon: "clipboard-copy",
			editorCheckCallback: (checking, editor) => {
				if (!this.settings.enabled) return false;
				if (!checking) void this.copy(editor);
				return true;
			},
		});
	}

	private get settings(): PluginSettings["clipboard"] {
		return this.plugin.settings.clipboard;
	}

	private get options(): TableOptions {
		return { ...this.settings, mergedCells: this.plugin.settings.excelToMd.mergedCells };
	}

	/** 通常の貼り付け。変換しない場合は何もせず、Obsidianやほかのプラグインの処理に任せる。 */
	private onPaste(evt: ClipboardEvent, editor: Editor): void {
		const data = evt.clipboardData;
		if (!this.settings.enabled || !this.settings.autoPaste || evt.defaultPrevented || !data) return;
		const target = evt.target as Partial<Element> | null;
		if (target?.closest?.(`${TABLE_WIDGET}, input, textarea`)) return;
		if (editor.listSelections().length > 1 || this.originalEnabled()) return;
		const plainOnly = data.types.every((t) => t === "text/plain");
		let lines: string[];
		let grid: Grid | null;
		try {
			grid = detectTable({ html: data.getData("text/html"), text: data.getData("text/plain") }, plainOnly, this.options.mergedCells);
			if (!grid || insertPlace(editor) !== "ok") return;
			lines = gridToMarkdown(grid, this.options);
		} catch (e) {
			console.error("Excel Markdown Converter: 貼り付けの変換に失敗しました。", e);
			return;
		}
		if (!lines.length) return;
		evt.preventDefault();
		insertTable(editor, lines);
		this.done([grid]);
	}

	/** 統合元のプラグインはほかの処理の有無を調べずに挿入するため、両方が有効だと表が二重になる。 */
	private originalEnabled(): boolean {
		const { plugins } = this.plugin.app as { plugins?: { enabledPlugins?: Set<string> } };
		return plugins?.enabledPlugins?.has("obsidian-excel-to-markdown-table") ?? false;
	}

	private onMenu(menu: Menu, editor: Editor): void {
		if (!this.settings.enabled || !this.settings.menu) return;
		const item = (title: string, icon: string, run: () => void): void => void menu.addItem((i) => i.setSection("excel-markdown-converter").setTitle(title).setIcon(icon).onClick(run));
		item(PASTE, "clipboard-paste", () => void this.paste(editor));
		if (selectedTables(editor).length) item(COPY, "clipboard-copy", () => void this.copy(editor));
	}

	private async paste(editor: Editor): Promise<void> {
		try {
			const content = await readClipboard();
			if (insertPlace(editor) === "table") return void notice("Markdownの表の途中には貼り付けられません。表の外にカーソルを置いてください。");
			if (!content.html.includes("<table") && hasMarkdownTable(content.text)) return insertTable(editor, content.text.trim().split(/\r\n?|\n/));
			const grids = readTables(content, this.options.mergedCells);
			const lines = grids.map((g) => gridToMarkdown(g, this.options)).filter((l) => l.length).flatMap((l, i) => (i ? ["", ...l] : l));
			if (!lines.length) return void notice("クリップボードに表のデータがありません。");
			insertTable(editor, lines);
			this.done(grids);
		} catch (e) {
			notice(`クリップボードから貼り付けられませんでした。\n${e instanceof Error ? e.message : String(e)}`);
		}
	}

	private async copy(editor: Editor): Promise<void> {
		const tables = selectedTables(editor);
		if (!tables.length) return void notice("Markdownの表が見つかりません。表の中にカーソルを置くか、表を選択してください。");
		try {
			await writeClipboard(activeDocument, tablesToClipboard(tables, this.settings.safeCopy));
			if (this.settings.notify) notice("表をExcel用にコピーしました。", 4000);
		} catch (e) {
			notice(`クリップボードにコピーできませんでした。\n${e instanceof Error ? e.message : String(e)}`);
		}
	}

	private done(grids: Grid[]): void {
		const cells = grids.reduce((n, g) => n + g.length * g[0].length, 0);
		if (cells > LARGE_CELLS) notice(`セルが ${cells.toLocaleString()} 個ある大きい表を貼り付けました。ノートの表示が重い場合は、元に戻してファイル変換を使ってください。`);
		else if (this.settings.notify) notice(`Markdownの表に変換しました（${grids.map((g) => `${g.length} 行 × ${g[0].length} 列`).join("、")}）。`, 4000);
	}
}
