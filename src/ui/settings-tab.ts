import { type App, Platform, PluginSettingTab, Setting } from "obsidian";
import type ExcelMarkdownPlugin from "../main";
import { type PluginSettings, mergeSettings } from "../settings";
import { ask } from "./common";
import { clipboardOptions, commonOptions, excelToMdOptions, mdToExcelOptions } from "./options";

export class SettingsTab extends PluginSettingTab {
	constructor(app: App, private readonly plugin: ExcelMarkdownPlugin) {
		super(app, plugin);
	}

	display(): void {
		const el = this.containerEl;
		el.empty();
		el.addClass("excel-md-settings");
		const s = this.plugin.settings;
		const save = (): void => void this.plugin.saveSettings();
		// モバイル版で使えるのはクリップボード変換だけ
		if (!Platform.isMobile) this.fileOptions(el, s, save);
		new Setting(el).setName("クリップボード変換").setHeading();
		clipboardOptions(el, s, save);
		if (!Platform.isMobile) this.otherFeatures(el);
		this.reset(el);
	}

	private fileOptions(el: HTMLElement, s: PluginSettings, save: () => void): void {
		new Setting(el).setName("保存場所と動作").setHeading();
		commonOptions(this.app, el, s, save);
		new Setting(el).setName("ExcelからMarkdownへの変換").setHeading();
		excelToMdOptions(el, s, save, true);
		new Setting(el).setName("MarkdownからExcelへの変換").setHeading();
		mdToExcelOptions(el, s, save, true);
	}

	private otherFeatures(el: HTMLElement): void {
		new Setting(el).setName("そのほかの機能").setHeading();
		new Setting(el).setName("Excelの1行を1つのノートに変換")
			.setDesc("Excelの表を、1行につき1つのノートに分けます。各列はノートのプロパティになり、一覧表示用の .base ファイルも作れます。部品や顧客などの一覧を、1件ずつノートで管理したいときに使います。元のExcelは変更しません。")
			.addButton((b) => b.setButtonText("Excelを選ぶ").onClick(() => this.plugin.rowsToNotes()));
	}

	private reset(el: HTMLElement): void {
		new Setting(el).setName("初期値に戻す").setDesc("このプラグインのすべての設定を初期値に戻します。").addButton((b) =>
			b.setButtonText("初期値に戻す").onClick(async () => {
				const ok = await ask(this.app, "設定を初期値に戻しますか", (c) => void c.createEl("p", { text: "変更した設定はすべて失われます。変換済みのファイルには影響しません。" }), [{ label: "初期値に戻す", value: true, warning: true }, { label: "キャンセル", value: false }], false);
				if (!ok) return;
				this.plugin.settings = mergeSettings(null);
				await this.plugin.saveSettings();
				this.display();
			}),
		);
	}
}
