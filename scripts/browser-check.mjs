/**
 * ビルド済みの main.js を実際のChromiumで動かし、Web Workerでの変換と画面操作を確認する。
 * Obsidian本体の代わりに tests/helpers/obsidian-browser.ts を使うため、実機での確認は別に必要。
 * 使い方: npm run build && npm run test:browser [-- スクリーンショットの保存先]
 */
import assert from "node:assert/strict";
import { mkdirSync, readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { join } from "node:path";
import esbuild from "esbuild";

const { chromium } = createRequire(import.meta.url)("playwright");
const shots = process.argv[2];
if (shots) mkdirSync(shots, { recursive: true });

const bundle = await esbuild.build({
	stdin: { contents: 'export * as obsidian from "./tests/helpers/obsidian-browser"; export * as fixtures from "./tests/helpers/fixtures"; export { EXCEL } from "./tests/helpers/clipboard-fixtures"; export { CmEditor } from "./tests/helpers/cm-editor"; export { Decoration, EditorView, WidgetType } from "@codemirror/view"; export { readExcel } from "./src/core/read-excel";', resolveDir: process.cwd(), loader: "ts" },
	bundle: true, write: false, format: "iife", globalName: "T", platform: "browser", define: { global: "window" }, logLevel: "error",
});
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 900, height: 1000 } });
const errors = [];
page.setDefaultTimeout(15000);
process.on("uncaughtException", async (e) => {
	console.error(String(e), "\n画面:", await page.locator("body").innerText().catch(() => ""), "\nエラー:", errors);
	process.exit(1);
});
page.on("pageerror", (e) => errors.push(String(e)));
page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
const requests = [];
page.on("request", (r) => /^https?:/.test(r.url()) && requests.push(r.url()));

// クリップボードを使えるように、通信をせずに localhost のページとして開く
await page.route("http://localhost/", (r) => r.fulfill({ contentType: "text/html", body: "<!doctype html>" }));
await page.context().grantPermissions(["clipboard-read", "clipboard-write"], { origin: "http://localhost" });
await page.goto("http://localhost/");
requests.length = 0;
await page.setContent(`<meta charset="utf-8"><style>
:root{--size-2-1:2px;--size-2-2:4px;--size-4-1:4px;--size-4-2:8px;--size-4-3:12px;--radius-s:4px;--background-modifier-border:#ccc;--background-modifier-hover:#eee;--text-error:#c22;--text-warning:#a60;--text-muted:#666}
body{font:15px sans-serif}.modal{width:640px;margin:16px auto;padding:16px;border:1px solid #ccc}.modal-title{font-size:1.3em}
.setting-item{display:flex;gap:12px;padding:8px 0;border-top:1px solid #eee}.setting-item-info{flex:1}.setting-item-control{display:flex;gap:8px;align-items:center;justify-content:end}.setting-item-description{font-size:.85em;color:#666}</style><style>${readFileSync("styles.css", "utf8")}</style>`);
await page.addScriptTag({ content: bundle.outputFiles[0].text });
await page.evaluate(async (src) => {
	const module = { exports: {} };
	new Function("module", "exports", "require", src)(module, module.exports, () => T.obsidian);
	const app = (window.app = new T.obsidian.App());
	const plugin = (window.plugin = new module.exports.default(app));
	await plugin.onload();
	window.put = async (path, bytes) => {
		const dir = path.split("/").slice(0, -1).join("/");
		if (dir && !app.vault.files.has(dir)) await app.vault.createFolder(dir);
		return typeof bytes === "string" ? app.vault.create(path, bytes) : app.vault.createBinary(path, bytes.slice().buffer);
	};
	window.menu = (path, name = "file-menu") => {
		const m = new T.obsidian.Menu();
		app.handlers.get(name)(m, Array.isArray(path) ? path.map((p) => app.vault.files.get(p)) : app.vault.files.get(path));
		return m.items;
	};
	window.run = (path, title) => window.menu(path).find((i) => i.title === title).run();
	window.text = (p) => new TextDecoder().decode(app.vault.files.get(p).data);
	window.paths = () => app.vault.getFiles().map((f) => f.path).sort();
	await window.put("業務/部品表.xlsx", await T.fixtures.richBook());
	await window.put("業務/グラフ.xlsx", await T.fixtures.chartBook());
	await window.put("メモ.md", "[[部品表.xlsx]] ![[グラフ.xlsx]]");
}, readFileSync("main.js", "utf8"));

const modal = page.locator(".modal").last();
const button = (name) => page.locator(".modal").last().getByRole("button", { name, exact: true });
const notices = () => page.evaluate(() => window.notices);
const waitNotice = async (n) => page.waitForFunction((n) => window.notices.length >= n, n, { timeout: 15000 });
const shot = async (name) => shots && page.screenshot({ path: join(shots, `${name}.png`), fullPage: true });
const step = (name) => console.log(`確認: ${name}`);

assert.deepEqual(await page.evaluate(() => window.menu("業務/部品表.xlsx").map((i) => i.title)), ["ExcelをMarkdownに変換", "ExcelをMarkdownに変換し、元のExcelをゴミ箱へ移動", "Excelのシートを選んでMarkdownに変換"]);
assert.deepEqual(await page.evaluate(() => window.menu("メモ.md").map((i) => i.title)), ["MarkdownをExcelに変換", "MarkdownをExcelに変換し、元のMarkdownをゴミ箱へ移動", "Markdownの表を選んでExcelに変換"]);
assert.deepEqual(await page.evaluate(() => window.menu("業務").map((i) => i.title)), ["フォルダ内のExcelをMarkdownに一括変換", "フォルダ内のMarkdownをExcelに一括変換"]);
step("右クリックメニュー");

await page.evaluate(() => window.run("業務/部品表.xlsx", "ExcelをMarkdownに変換"));
await button("変換").waitFor({ timeout: 15000 });
await shot("1_変換画面");
await button("全解除").click();
assert.equal(await button("変換").isDisabled(), true);
await button("全選択").click();
await button("変換").click();
await waitNotice(1);
assert.match((await notices())[0], /変換しました: 業務\/部品表\.md/);
const md = await page.evaluate(() => window.text("業務/部品表.md"));
assert.match(md, /class="ptb"/);
step("WorkerでのExcelからMarkdownへの変換と、変換画面");

await page.evaluate(() => window.run("業務/部品表.md", "MarkdownをExcelに変換"));
await button("変換").waitFor();
await modal.getByRole("textbox").first().fill("復元");
await button("変換").click();
await waitNotice(2);
const same = await page.evaluate(async () => {
	const read = async (p) => (await T.readExcel(app.vault.files.get(p).data, "xlsx", "x")).model.sheets.map((s) => [s.name, s.images.length, s.merges, [...s.rows].map(([r, c]) => [r, [...c].map(([k, x]) => [k, x.t, x.v, x.f])])]);
	return JSON.stringify(await read("業務/部品表.xlsx")) === JSON.stringify(await read("業務/復元.xlsx"));
});
assert.equal(same, true);
step("Excel → Markdown → Excel の往復で、値・数式・結合・画像が一致");

await page.evaluate(() => window.run("業務/グラフ.xlsx", "ExcelをMarkdownに変換し、元のExcelをゴミ箱へ移動"));
await button("変換").waitFor();
await button("変換").click();
await button("元ファイルを残す").waitFor({ timeout: 15000 });
await page.waitForTimeout(600);
assert.equal(await page.locator(".modal").count(), 1, "確認画面の上に進捗画面が重ならない");
await shot("2_情報が失われるときの確認");
await button("元ファイルを残す").click();
await waitNotice(3);
assert.ok((await page.evaluate(() => window.paths())).includes("業務/グラフ.xlsx"));
assert.match(await page.evaluate(() => window.text("メモ.md")), /グラフ\.xlsx/);
await page.locator(".excel-md-notice-button").last().click();
await shot("3_変換結果");
await button("閉じる").click();
step("保持できない情報の警告と、元ファイルの保護");

await page.evaluate(() => window.run("業務", "フォルダ内のExcelをMarkdownに一括変換"));
await button("一括変換").waitFor();
await shot("4_一括変換");
await button("一括変換").click();
await button("スキップ").waitFor({ timeout: 15000 });
await shot("5_同名ファイルの確認");
await modal.getByRole("checkbox").check();
await button("スキップ").click();
await button("閉じる").waitFor({ timeout: 15000 });
assert.match(await modal.innerText(), /スキップ 2 件/);
await button("閉じる").click();
step("一括変換と、同名ファイルの確認");

await page.evaluate(async () => {
	await window.put("大/大きい表.xlsx", await T.fixtures.largeBook(20000));
	plugin.settings.confirm = false;
	window.frames = [];
	let last = performance.now();
	const tick = () => { const n = performance.now(); window.frames.push(n - last); last = n; window.raf = requestAnimationFrame(tick); };
	tick();
	window.run("大/大きい表.xlsx", "ExcelをMarkdownに変換");
});
await page.locator(".excel-md-progress").waitFor({ timeout: 15000 });
await page.waitForTimeout(500);
await button("キャンセル").click();
await page.waitForFunction(() => window.notices.at(-1).includes("中止"), null, { timeout: 15000 });
assert.deepEqual((await page.evaluate(() => window.paths())).filter((p) => p.includes("大きい表")), ["大/大きい表.xlsx"]);
const count = (await notices()).length;
await page.evaluate(() => window.run("大/大きい表.xlsx", "ExcelをMarkdownに変換"));
await waitNotice(count + 1);
const worst = await page.evaluate(() => { cancelAnimationFrame(window.raf); return Math.max(...window.frames); });
assert.match((await notices()).at(-1), /変換しました/);
assert.ok(worst < 1000, `画面の停止が長い: ${worst}ms`);
step(`2万行の変換中のキャンセルと再実行（画面が止まった最長時間 ${Math.round(worst)}ms）`);

const openSettings = () => page.evaluate(() => { document.querySelectorAll(".notice").forEach((n) => n.remove()); plugin.tab.display(); document.body.append(plugin.tab.containerEl); });
await openSettings();
await page.getByRole("button", { name: "Excelを選ぶ" }).click();
await button("業務/部品表.xlsx").click();
await page.evaluate(() => plugin.tab.containerEl.remove());
await modal.getByRole("button", { name: /件のノートを作成/ }).waitFor({ timeout: 15000 });
await shot("6_行をノートに変換");
await modal.getByRole("button", { name: /件のノートを作成/ }).click();
await page.waitForFunction(() => /作成しました/.test(window.notices.at(-1)));
assert.ok((await page.evaluate(() => window.paths())).some((p) => p.endsWith(".base")));
step("設定画面から、行をノートに変換");

await openSettings();
await shot("7_設定画面");
await page.getByRole("button", { name: "初期値に戻す" }).click();
await button("初期値に戻す").click();
await page.waitForFunction(() => plugin.settings.confirm === true);
step("設定画面と初期化");

/* ---------- クリップボード変換 ---------- */
await page.evaluate(() => {
	plugin.tab.containerEl.remove();
	document.querySelectorAll(".notice").forEach((n) => n.remove());
	// Obsidianと同じく、貼り付けをプラグインに知らせ、処理されなければ標準の貼り付けをする
	window.edit = (text, extra = []) => {
		window.ed?.cm.destroy();
		window.ed = new T.CmEditor(text, [T.EditorView.domEventHandlers({ paste: (e) => (app.handlers.get("editor-paste")(e, window.ed), e.defaultPrevented) }), extra]);
		window.ed.cm.focus();
	};
	window.command = (id) => plugin.commands.find((c) => c.id === id).editorCheckCallback(false, window.ed);
	window.setClip = (html, text) => navigator.clipboard.write([new ClipboardItem({ "text/plain": new Blob([text], { type: "text/plain" }), ...(html ? { "text/html": new Blob([html], { type: "text/html" }) } : {}) })]);
	window.pasted = null;
	document.addEventListener("paste", (e) => (window.pasted = { html: e.clipboardData.getData("text/html"), text: e.clipboardData.getData("text/plain") }), true);
});
const value = () => page.evaluate(() => window.ed.getValue());
const expected = "| 品番 | 名称 | 数量 | 日付 |\n|---|---|---:|---|\n| 001 | 六角ボルト\\|M6<br>長さ  20 とワッシャー | 1,200 | 2026/12/30 |\n| A-2 |  | -5 |  |\n";
await page.evaluate(async () => { window.edit("‸"); await window.setClip(T.EXCEL.html, T.EXCEL.text); });
await page.keyboard.press("Control+v");
assert.equal(await value(), expected);
await page.evaluate(() => window.ed.undo());
assert.equal(await value(), "");
await page.keyboard.press("Control+Shift+v");
assert.match(await value(), /^品番\t名称/, "書式なしの貼り付けは変換しない");
await page.evaluate(() => { window.edit("‸"); window.command("paste-as-markdown-table"); });
await page.waitForFunction(() => window.ed.getValue() !== "");
assert.equal(await value(), expected);
step("Ctrl+Vの自動変換、書式なしの貼り付け、コマンドでの貼り付け");

await page.evaluate(() => { window.edit("| 値 |\n|---|\n| ‸001 |\n| =1+1 |\n| a<br>b |"); window.command("copy-table-for-excel"); });
await page.evaluate(() => { window.edit("‸"); plugin.settings.clipboard.autoPaste = false; });
await page.keyboard.press("Control+v");
const copied = await page.evaluate(() => window.pasted);
assert.equal(copied.text.replace(/\r/g, ""), `値\n001\n'=1+1\n"a\nb"`);
assert.equal((copied.html.match(/mso-number-format:'\\@'/g) ?? []).length, 2, "Excelの文字列指定が、クリップボードに残る");
assert.equal(await value(), copied.text.replace(/\r/g, ""), "自動変換が無効なら、標準の貼り付けになる");
await page.evaluate(() => (plugin.settings.clipboard.autoPaste = true));
step("Excel用のコピー（TSVと、文字列指定付きのHTML）と、自動変換が無効のときの貼り付け");

await page.evaluate(() => {
	class Table extends T.WidgetType {
		toDOM() { const d = document.createElement("div"); d.className = "cm-table-widget"; const c = document.createElement("div"); c.tabIndex = 0; c.textContent = "セル"; d.append(c); return d; }
		ignoreEvent() { return true; }
	}
	const doc = "前\n\n| a |\n|---|\n| 1 |\n\n後";
	window.edit("‸" + doc, T.EditorView.decorations.of(T.Decoration.set([T.Decoration.replace({ widget: new Table(), block: true }).range(3, 18)])));
	document.querySelector(".cm-table-widget div").focus();
	window.command("copy-table-for-excel");
});
assert.equal((await page.evaluate(() => navigator.clipboard.readText())).replace(/\r/g, ""), "a\n1");
step("ライブプレビューの表のセルを編集中のコピー");

const mobile = await page.evaluate(async (src) => {
	T.obsidian.Platform.isMobile = true;
	const module = { exports: {} };
	new Function("module", "exports", "require", src)(module, module.exports, () => T.obsidian);
	const p = new module.exports.default(new T.obsidian.App());
	await p.onload();
	p.tab.display();
	return { commands: p.commands.map((c) => c.id), headings: [...p.tab.containerEl.querySelectorAll(".setting-item-heading")].map((h) => h.innerText || h.textContent), menu: p.app.handlers.has("file-menu") };
}, readFileSync("main.js", "utf8"));
assert.deepEqual(mobile, { commands: ["paste-as-markdown-table", "copy-table-for-excel"], headings: ["クリップボード変換"], menu: false });
step("モバイル版では、クリップボード変換だけを使える");

assert.deepEqual(errors, []);
assert.deepEqual(requests, [], "外部との通信がない");
step("エラーと外部通信がないこと");
await browser.close();
