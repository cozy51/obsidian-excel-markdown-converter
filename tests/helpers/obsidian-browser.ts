/** ビルドした main.js をブラウザで動かすための、Obsidian APIの代用品（画面部分）。実機の代わりにはならない。 */
export * from "./obsidian-mock";
import { App as BaseApp, TFile } from "./obsidian-mock";

type Opts = { text?: string; cls?: string; attr?: Record<string, string>; type?: string; href?: string };
declare global {
	interface Window {
		notices: string[];
	}
}
window.notices = [];

function make(this: Node, tag: string, o: Opts = {}): HTMLElement {
	const el = document.createElement(tag);
	if (o.text !== undefined) el.textContent = o.text;
	if (o.cls) el.className = o.cls;
	if (o.type) el.setAttribute("type", o.type);
	if (o.href) el.setAttribute("href", o.href);
	for (const [k, v] of Object.entries(o.attr ?? {})) el.setAttribute(k, v);
	this.appendChild(el);
	return el;
}
Object.assign(Node.prototype, {
	createEl: make,
	createDiv(this: Node, o?: Opts) { return make.call(this, "div", o); },
	createSpan(this: Node, o?: Opts) { return make.call(this, "span", o); },
	empty(this: Node) { this.textContent = ""; },
	setText(this: Node, t: string) { this.textContent = t; },
	addClass(this: Element, c: string) { this.classList.add(c); },
});
Object.assign(window, { activeDocument: document, createFragment: (fn: (f: DocumentFragment) => void) => { const f = document.createDocumentFragment(); fn(f); return f; } });

export class Notice {
	constructor(m: string | DocumentFragment) {
		const el = make.call(document.body, "div", { cls: "notice" });
		el.append(m);
		window.notices.push(el.textContent);
	}
}
export class Modal {
	containerEl = document.createElement("div");
	modalEl = make.call(this.containerEl, "div", { cls: "modal" });
	titleEl = make.call(this.modalEl, "div", { cls: "modal-title" });
	contentEl = make.call(this.modalEl, "div", { cls: "modal-content" });
	constructor(public app: App) { this.containerEl.className = "modal-container"; }
	setTitle(t: string): this { this.titleEl.textContent = t; return this; }
	open(): void { document.body.appendChild(this.containerEl); this.onOpen(); }
	close(): void { this.containerEl.remove(); this.onClose(); }
	onOpen(): void {}
	onClose(): void {}
}
export class FuzzySuggestModal extends Modal {
	setPlaceholder(): void {}
	getItems(): unknown[] { return []; }
	getItemText(_item: unknown): string { return ""; }
	onChooseItem(_item: unknown): void {}
	onOpen(): void {
		for (const x of this.getItems()) {
			const b = make.call(this.contentEl, "button", { text: this.getItemText(x) }) as HTMLButtonElement;
			b.addEventListener("click", () => { this.close(); this.onChooseItem(x); });
		}
	}
}
export class AbstractInputSuggest { constructor(public app: App) {} }

class Text {
	inputEl: HTMLInputElement;
	constructor(p: HTMLElement, type = "text") { this.inputEl = make.call(p, "input", { type }) as HTMLInputElement; }
	setPlaceholder(v: string): this { this.inputEl.placeholder = v; return this; }
	setValue(v: string): this { this.inputEl.value = v; return this; }
	onChange(fn: (v: string) => void): this { this.inputEl.addEventListener("input", () => fn(this.inputEl.value)); return this; }
}
class Toggle {
	inputEl: HTMLInputElement;
	constructor(p: HTMLElement) { this.inputEl = make.call(p, "input", { type: "checkbox" }) as HTMLInputElement; }
	setValue(v: boolean): this { this.inputEl.checked = v; return this; }
	onChange(fn: (v: boolean) => void): this { this.inputEl.addEventListener("change", () => fn(this.inputEl.checked)); return this; }
}
class Dropdown {
	selectEl: HTMLSelectElement;
	constructor(p: HTMLElement) { this.selectEl = make.call(p, "select") as HTMLSelectElement; }
	addOption(v: string, t: string): this { this.selectEl.add(new Option(t, v)); return this; }
	addOptions(o: Record<string, string>): this { for (const [k, v] of Object.entries(o)) this.addOption(k, v); return this; }
	setValue(v: string): this { this.selectEl.value = v; return this; }
	onChange(fn: (v: string) => void): this { this.selectEl.addEventListener("change", () => fn(this.selectEl.value)); return this; }
}
class Button {
	buttonEl: HTMLButtonElement;
	constructor(p: HTMLElement) { this.buttonEl = make.call(p, "button") as HTMLButtonElement; }
	setButtonText(t: string): this { this.buttonEl.textContent = t; return this; }
	setCta(): this { this.buttonEl.classList.add("mod-cta"); return this; }
	setDisabled(v: boolean): this { this.buttonEl.disabled = v; return this; }
	onClick(fn: () => void): this { this.buttonEl.addEventListener("click", fn); return this; }
}
export class Setting {
	settingEl: HTMLElement;
	info: HTMLElement;
	nameEl: HTMLElement;
	descEl: HTMLElement;
	controlEl: HTMLElement;
	constructor(p: HTMLElement) {
		this.settingEl = make.call(p, "div", { cls: "setting-item" });
		this.info = make.call(this.settingEl, "div", { cls: "setting-item-info" });
		this.nameEl = make.call(this.info, "div", { cls: "setting-item-name" });
		this.descEl = make.call(this.info, "div", { cls: "setting-item-description" });
		this.controlEl = make.call(this.settingEl, "div", { cls: "setting-item-control" });
	}
	setName(t: string): this { this.nameEl.textContent = t; return this; }
	setDesc(t: string): this { this.descEl.textContent = t; return this; }
	setClass(c: string): this { this.settingEl.classList.add(c); return this; }
	setHeading(): this { return this.setClass("setting-item-heading"); }
	addText(fn: (c: Text) => void): this { fn(new Text(this.controlEl)); return this; }
	addToggle(fn: (c: Toggle) => void): this { fn(new Toggle(this.controlEl)); return this; }
	addDropdown(fn: (c: Dropdown) => void): this { fn(new Dropdown(this.controlEl)); return this; }
	addButton(fn: (c: Button) => void): this { fn(new Button(this.controlEl)); return this; }
}
export class PluginSettingTab { containerEl = document.createElement("div"); constructor(public app: App) {} }

export interface MenuEntry { title: string; run: () => void }
export class Menu {
	items: MenuEntry[] = [];
	addItem(fn: (i: unknown) => void): void {
		const e: MenuEntry = { title: "", run: () => {} };
		const item = { setSection: () => item, setIcon: () => item, setTitle: (t: string) => ((e.title = t), item), onClick: (f: () => void) => ((e.run = f), item) };
		fn(item);
		this.items.push(e);
	}
}

export class App extends BaseApp {
	handlers = new Map<string, (...a: unknown[]) => void>();
	active: TFile | null = null;
	workspace = {
		on: (name: string, fn: (...a: unknown[]) => void) => void this.handlers.set(name, fn),
		getActiveFile: () => this.active,
		openLinkText: () => Promise.resolve(),
	};
}
export class Plugin {
	commands: { id: string; name: string; callback?: () => void; checkCallback?: (c: boolean) => boolean; editorCheckCallback?: (c: boolean, e: unknown) => boolean }[] = [];
	tab: { display(): void; containerEl: HTMLElement } | null = null;
	data: unknown = null;
	constructor(public app: App) {}
	addSettingTab(t: never): void { this.tab = t; }
	registerEvent(): void {}
	addCommand(c: never): void { this.commands.push(c); }
	loadData(): Promise<unknown> { return Promise.resolve(this.data); }
	saveData(d: unknown): Promise<void> { this.data = structuredClone(d); return Promise.resolve(); }
}
