import { beforeEach, describe, expect, it } from "vitest";
import type { App as ObsidianApp, TFile } from "obsidian";
import * as core from "../src/core/engine";
import { readExcel } from "../src/core/read-excel";
import { mergeSettings, type PluginSettings } from "../src/settings";
import { type Interaction, type Job, Converter, runBatch } from "../src/vault/converter";
import { reportMarkdown, saveReport, summaryLine } from "../src/vault/report";
import { baseText, propertyNames, rowsToNotes } from "../src/vault/rows-to-notes";
import { safeFolder, safeName } from "../src/vault/files";
import { CancelledError, type Engine } from "../src/worker/client";
import { App } from "./helpers/obsidian-mock";
import { chartBook, richBook, simpleBook } from "./helpers/fixtures";

(globalThis as { window?: unknown }).window ??= globalThis;

const engine: Engine = {
	async call(op, args, signal) {
		if (signal?.aborted) throw new CancelledError();
		const r = await (core[op] as (...a: unknown[]) => unknown)(...args);
		if (signal?.aborted) throw new CancelledError();
		return r as never;
	},
	dispose() {},
};

let app: App;
let conv: Converter;
let asked: string[];
let ui: Interaction;
let answer: { conflict: "overwrite" | "skip" | "rename" | "cancel"; loss: boolean };

beforeEach(() => {
	app = new App();
	conv = new Converter(app as unknown as ObsidianApp, engine);
	asked = [];
	answer = { conflict: "rename", loss: true };
	ui = {
		conflict: (_s, p) => (asked.push(`conflict:${p}`), Promise.resolve(answer.conflict)),
		acceptLoss: (s) => (asked.push(`loss:${s.path}`), Promise.resolve(answer.loss)),
		progress() {},
	};
});

async function put(path: string, data: string | Uint8Array): Promise<TFile> {
	const parts = path.split("/").slice(0, -1);
	for (let i = 1; i <= parts.length; i++) if (!app.vault.getAbstractFileByPath(parts.slice(0, i).join("/"))) await app.vault.createFolder(parts.slice(0, i).join("/"));
	const f = typeof data === "string" ? await app.vault.create(path, data) : await app.vault.createBinary(path, data.slice().buffer);
	return f as unknown as TFile;
}
const text = (path: string): string => new TextDecoder().decode((app.vault.getAbstractFileByPath(path) as unknown as { data: Uint8Array } | null)?.data);
const paths = (): string[] => app.vault.getFiles().map((f) => f.path).sort();
const snapshot = (): string => JSON.stringify(app.vault.getFiles().map((f) => [f.path, [...f.data].join()]).sort());
const job = (source: TFile, o: Partial<Job> = {}, s: Partial<PluginSettings> = {}): Job => ({ source, settings: mergeSettings(s), original: "keep", ...o });

describe("変換と保存", () => {
	it("画像・補助メタデータを保存し、Vault内の往復で書式と画像が戻る", async () => {
		const src = await put("業務/部品表.xlsx", await richBook());
		const r = await conv.run(job(src), ui);
		expect(r.error).toBeNull();
		expect(r.outputs).toEqual(["業務/部品表.md"]);
		expect(r.meta).toBe("attachments/excel-meta/部品表.excel.json");
		expect(r.images[0]).toMatch(/^attachments\/部品表_.+_01\.png$/);
		const md = text("業務/部品表.md");
		expect(md).not.toMatch(/[\uE000\uE001]/);
		expect(text(r.meta!)).not.toMatch(/[\uE000\uE001]/);
		for (const i of r.images) expect(md).toContain(`![[${i}]]`);
		expect(md).not.toContain("base64");

		const back = await conv.run(job(app.vault.getAbstractFileByPath("業務/部品表.md") as unknown as TFile, { name: "復元" }), ui);
		expect(back.error).toBeNull();
		const a = (await readExcel(await richBook(), "xlsx", "x")).model;
		const b = (await readExcel((app.vault.getAbstractFileByPath("業務/復元.xlsx") as unknown as { data: Uint8Array }).data, "xlsx", "x")).model;
		expect(b.sheets.map((s) => s.name)).toEqual(a.sheets.map((s) => s.name));
		expect(b.sheets.map((s) => s.images.length)).toEqual(a.sheets.map((s) => s.images.length));
		expect(b.sheets.map((s) => s.merges)).toEqual(a.sheets.map((s) => s.merges));
	});

	it("Markdown形式の画像リンクでも往復で画像が戻る", async () => {
		const src = await put("部品 表(1).xlsx", await richBook());
		const r = await conv.run(job(src, {}, { imageLink: "markdown" }), ui);
		expect(text(r.outputs[0])).toMatch(/!\[\]\(attachments\//);
		const back = await conv.run(job(app.vault.getAbstractFileByPath(r.outputs[0]) as unknown as TFile, { name: "復元" }), ui);
		expect(back.stats?.images).toBe(r.stats?.images);
	});

	it("シートごとに分割し、画像の保存先を変換先からの相対で指定できる", async () => {
		const src = await put("a/b.xlsx", await richBook());
		const s = mergeSettings({ imageFolder: "./img" });
		s.excelToMd.layout = "split";
		const r = await conv.run({ source: src, settings: s, original: "keep" }, ui);
		expect(r.outputs.length).toBeGreaterThan(1);
		expect(r.outputs.every((p) => p.startsWith("a/b_"))).toBe(true);
		expect(r.images[0]).toMatch(/^a\/img\//);
	});

	it("分割したファイルに元の並び順の番号を付け、一部だけ選んでも番号を変えない", async () => {
		const src = await put("a.xlsx", await simpleBook());
		const s = mergeSettings(null);
		s.excelToMd.layout = "split";
		expect((await conv.run({ source: src, settings: s, original: "keep" }, ui)).outputs).toEqual(["a_01_部品一覧.md", "a_02_改訂履歴.md"]);
		s.excelToMd.sheets = ["改訂履歴"];
		s.conflict = "overwrite";
		expect((await conv.run({ source: src, settings: s, original: "keep" }, ui)).outputs).toEqual(["a_02_改訂履歴.md"]);
	});

	it("同じ画像は再利用し、内容が違えば別名にする", async () => {
		const src = await put("b.xlsx", await richBook());
		const r1 = await conv.run(job(src), ui);
		const r2 = await conv.run(job(src), ui);
		expect(r2.images).toEqual(r1.images);
		await app.vault.modify(app.vault.getAbstractFileByPath(r1.images[0]) as never, "別の画像");
		const r3 = await conv.run(job(src), ui);
		expect(r3.images[0]).not.toBe(r1.images[0]);
		expect(text(r1.images[0])).toBe("別の画像");
	});
});

describe("同名ファイル", () => {
	it("確認し、別名・スキップ・上書き・中止に従う", async () => {
		const src = await put("a.xlsx", await simpleBook());
		await put("a.md", "既存のノート");
		const before = snapshot();
		answer.conflict = "skip";
		expect((await conv.run(job(src), ui)).status).toBe("skipped");
		expect(snapshot()).toBe(before);
		answer.conflict = "cancel";
		expect((await conv.run(job(src), ui)).status).toBe("cancelled");
		expect(snapshot()).toBe(before);
		answer.conflict = "rename";
		expect((await conv.run(job(src), ui)).outputs).toEqual(["a_2.md"]);
		expect(text("a.md")).toBe("既存のノート");
		answer.conflict = "overwrite";
		expect((await conv.run(job(src), ui)).outputs).toEqual(["a.md"]);
		expect(text("a.md")).toContain("# a");
		expect(asked.filter((x) => x === "conflict:a.md")).toHaveLength(4);
	});

	it("大文字小文字だけが違う名前も同名として扱う", async () => {
		const src = await put("Data.xlsx", await simpleBook());
		await put("data.md", "既存");
		expect((await conv.run(job(src), ui)).outputs).toEqual(["Data_2.md"]);
	});

	it("既存のExcelを上書きするときは、上書き前のファイルを残す", async () => {
		const original = await chartBook();
		await put("a.xlsx", original);
		const md = await put("a.md", "|a|\n|-|\n|1|\n");
		const r = await conv.run(job(md, {}, { conflict: "overwrite" }), ui);
		expect(r.outputs).toEqual(["a.xlsx"]);
		expect([...(app.vault.getAbstractFileByPath("変換前バックアップ/a.xlsx") as unknown as { data: Uint8Array }).data]).toEqual([...original]);
	});

	it("上書きで再変換しても補助メタデータが増えない", async () => {
		const src = await put("a.xlsx", await simpleBook());
		await conv.run(job(src), ui);
		await conv.run(job(src, {}, { conflict: "overwrite" }), ui);
		expect(paths().filter((p) => p.endsWith(".json"))).toHaveLength(1);
	});
});

describe("リンクの更新", () => {
	it("各形式のリンクを更新し、同名の別ファイル・コード・外部URLは変えない", async () => {
		const src = await put("業務/一覧.xlsx", await simpleBook());
		await put("保管/一覧.xlsx", await simpleBook());
		const sheet = (await core.inspectExcel(await simpleBook(), "xlsx", "x")).sheets[0].name;
		await put("業務/メモ.md", [
			"---", 'ref: "[[業務/一覧.xlsx|表]]"', 'list: "[[保管/一覧.xlsx]]"', "---",
			"[[一覧.xlsx]] ![[一覧.xlsx]] [[一覧.xlsx|表示名]]", `[[一覧.xlsx#${sheet}]]`, "[資料](一覧.xlsx) [資料](<./一覧.xlsx> \"題\") [x](../業務/%E4%B8%80%E8%A6%A7.xlsx)",
			"| a |", "|-|", "| [[業務/一覧.xlsx\\|表]] |", "`[[一覧.xlsx]]` [[保管/一覧.xlsx]] https://example.com/一覧.xlsx",
		].join("\n"));
		await put("図.canvas", JSON.stringify({ nodes: [{ id: "1", type: "file", file: "業務/一覧.xlsx" }, { id: "2", type: "text", text: "[[業務/一覧.xlsx]] と [[保管/一覧.xlsx]]" }], edges: [] }));
		const r = await conv.run(job(src, { original: "trash" }), ui);
		expect(r.error).toBeNull();
		expect(r.links).toEqual({ updated: 11, files: 2, unresolved: 0 });
		const t = text("業務/メモ.md").split("\n");
		expect(t[1]).toBe('ref: "[[業務/一覧|表]]"');
		expect(t[2]).toBe('list: "[[保管/一覧.xlsx]]"');
		expect(t[4]).toBe("[[一覧]] ![[一覧]] [[一覧|表示名]]");
		expect(t[5]).toBe(`[[一覧#${sheet}]]`);
		expect(t[6]).toMatch(/^\[資料\]\(\S*\.md\) \[資料\]\(<\.\/一覧\.md> "題"\) \[x\]\(\.\.\/\S+\.md\)$/);
		expect(t[9]).toBe("| [[業務/一覧\\|表]] |");
		expect(t[10]).toBe("`[[一覧.xlsx]]` [[保管/一覧.xlsx]] https://example.com/一覧.xlsx");
		const c = JSON.parse(text("図.canvas")) as { nodes: { file?: string; text?: string }[] };
		expect(c.nodes[0].file).toBe("業務/一覧.md");
		expect(c.nodes[1].text).toBe("[[業務/一覧]] と [[保管/一覧.xlsx]]");
		expect(app.vault.trashed).toEqual([{ path: "業務/一覧.xlsx", system: true }]);
		// 更新後のリンクがすべて変換先を指す
		for (const l of app.metadataCache.getFileCache(app.vault.getAbstractFileByPath("業務/メモ.md") as never)!.links) expect(app.metadataCache.getFirstLinkpathDest(l.link.split("#")[0], "業務/メモ.md")).not.toBeNull();
	});

	it("別フォルダへ出力しても、同名のノートと区別できるリンクにする", async () => {
		const src = await put("a/表.xlsx", await simpleBook());
		await put("a/表.md", "別のノート");
		await put("a/メモ.md", "[[表.xlsx]]");
		const r = await conv.run(job(src, { original: "backup", folder: "出力" }), ui);
		expect(r.links?.updated).toBe(1);
		expect(text("a/メモ.md")).toBe("[[出力/表]]");
		expect(paths()).toContain("変換前バックアップ/表.xlsx");
	});

	it("元ファイルを残す場合はリンクを変えない（設定で常に更新もできる）", async () => {
		const src = await put("a.xlsx", await simpleBook());
		await put("m.md", "[[a.xlsx]]");
		await conv.run(job(src), ui);
		expect(text("m.md")).toBe("[[a.xlsx]]");
		await conv.run(job(src, {}, { links: "always", conflict: "overwrite" }), ui);
		expect(text("m.md")).toBe("[[a]]");
	});

	it("分割で宛先を決められないリンクがあれば、書き換えず元ファイルを残す", async () => {
		const src = await put("a.xlsx", await richBook());
		await put("m.md", "[[a.xlsx]]");
		const s = mergeSettings(null);
		s.excelToMd.layout = "split";
		const r = await conv.run({ source: src, settings: s, original: "trash" }, ui);
		expect(text("m.md")).toBe("[[a.xlsx]]");
		expect(r.links?.unresolved).toBe(1);
		expect(paths()).toContain("a.xlsx");
		expect(r.original).toContain("残しました");
	});

	it("MarkdownからExcelへの置換でもリンクを更新する", async () => {
		const src = await put("n/a.md", "# a\n\n## S\n\n| x |\n|---|\n| 1 |\n");
		await put("m.md", "[[a]] [[n/a.md|A]] [t](n/a.md)");
		const r = await conv.run(job(src, { original: "backup" }), ui);
		expect(r.error).toBeNull();
		expect(text("m.md")).toBe("[[a.xlsx]] [[n/a.xlsx|A]] [t](n/a.xlsx)");
		expect(paths()).toEqual(["m.md", "n/a.xlsx", "変換前バックアップ/a.md"]);
	});
});

describe("元ファイルの保護", () => {
	it("保持できない情報があるときは確認し、断れば残す。完全削除は行わない", async () => {
		const src = await put("c.xlsx", await chartBook());
		answer.loss = false;
		const r = await conv.run(job(src, { original: "trash" }), ui);
		expect(asked).toContain("loss:c.xlsx");
		expect(r.status).toBe("success");
		expect(paths()).toContain("c.xlsx");
		answer.loss = true;
		await conv.run(job(src, { original: "delete", deleteConfirmed: true }), ui);
		expect(paths()).toContain("c.xlsx");
		await conv.run(job(src, { original: "trash" }), ui);
		expect(paths()).not.toContain("c.xlsx");
	});

	it("完全削除は明示的な確認がある場合だけ行う", async () => {
		const src = await put("a.xlsx", await simpleBook());
		await conv.run(job(src, { original: "delete" }), ui);
		expect(paths()).toContain("a.xlsx");
		await conv.run(job(src, { original: "delete", deleteConfirmed: true }), ui);
		expect(paths()).not.toContain("a.xlsx");
	});

	it("一部のシート・表だけを変換したとき、または復元情報を参照できないときは、元ファイルを残す", async () => {
		const book = await simpleBook();
		const partial = mergeSettings(null);
		partial.excelToMd.sheets = ["部品一覧"];
		const src = await put("a.xlsx", book);
		const r = await conv.run({ source: src, settings: partial, original: "delete", deleteConfirmed: true }, ui);
		expect(r.issues.some((i) => i.level === "critical" && i.message.includes("改訂履歴"))).toBe(true);
		expect(paths()).toContain("a.xlsx");

		const unlinked = mergeSettings(null);
		unlinked.excelToMd.addProperties = false;
		await conv.run({ source: src, settings: unlinked, original: "delete", deleteConfirmed: true }, ui);
		expect(paths()).toContain("a.xlsx");

		const md = await put("n.md", "## A\n\n|x|\n|-|\n|1|\n\n## B\n\n|y|\n|-|\n|2|\n");
		const one = mergeSettings(null);
		one.mdToExcel.tables = [0];
		const m = await conv.run({ source: md, settings: one, original: "delete", deleteConfirmed: true }, ui);
		expect(m.issues.some((i) => i.level === "critical" && i.message.includes("B"))).toBe(true);
		expect(paths()).toContain("n.md");
	});

	it.each(["m.md", "a.md", "png", "json", "trash", "backup"])("途中で失敗したら、すべて元に戻す（%s）", async (where) => {
		const src = await put("a.xlsx", await richBook());
		await put("0.md", "[[a.xlsx]]");
		await put("m.md", "[[a.xlsx]] 本文");
		const before = snapshot();
		app.vault.failOn = (op, p) => (where === "trash" ? op === "trash" : where === "backup" ? op === "rename" : p.endsWith(where));
		let armed = true;
		const fail = app.vault.failOn;
		app.vault.failOn = (op, p) => armed && fail(op, p) && !(armed = false);
		const r = await conv.run(job(src, { original: where === "backup" ? "backup" : "trash" }), ui);
		expect(r.status).toBe("failed");
		expect(snapshot()).toBe(before);
		expect(app.vault.getAbstractFileByPath("attachments")).toBeNull();
	});

	it("壊れたExcelは失敗として報告し、何も変えない", async () => {
		const src = await put("a.xlsx", "これはExcelではない");
		const before = snapshot();
		const r = await conv.run(job(src, { original: "trash" }), ui);
		expect(r.status).toBe("failed");
		expect(r.error).toBeTruthy();
		expect(snapshot()).toBe(before);
	});

	it("変換中に元ファイルが変わったら残す", async () => {
		const src = await put("a.xlsx", await simpleBook());
		ui.progress = (m) => void (m.includes("リンク") && app.vault.modify(src as never, "変更"));
		const r = await conv.run(job(src, { original: "trash" }), ui);
		expect(r.original).toContain("変更されたため");
		expect(paths()).toContain("a.xlsx");
	});
});

describe("一括変換", () => {
	it("一部が失敗しても続け、同じ変換先になるファイルは別名にする", async () => {
		const files = [await put("a.xlsx", await simpleBook()), await put("a.csv", "x,y\n001,2\n"), await put("b.xlsx", "壊れ"), await put("s/c.xlsx", await simpleBook())];
		const r = await runBatch(conv, files.map((f) => job(f, {}, { conflict: "overwrite" })), ui, new AbortController().signal, () => {});
		expect(r.map((x) => x.status)).toEqual(["success", "success", "failed", "success"]);
		expect(r[1].outputs).toEqual(["a_2.md"]);
		expect(text("a_2.md")).toContain("001");
		expect(summaryLine(r)).toContain("成功 3 件、失敗 1 件");
	});

	it("途中で中止でき、作りかけのファイルを残さない", async () => {
		const files = [await put("a.xlsx", await simpleBook()), await put("b.xlsx", await simpleBook()), await put("c.xlsx", await simpleBook())];
		const ac = new AbortController();
		ui.progress = (m) => void (m.includes("画像") && paths().includes("a.md") && ac.abort());
		const r = await runBatch(conv, files.map((f) => job(f)), ui, ac.signal, () => {});
		expect(r.map((x) => x.status)).toEqual(["success", "cancelled"]);
		expect(paths()).not.toContain("b.md");
		expect(paths()).not.toContain("attachments/excel-meta/b.excel.json");
	});
});

describe("レポート", () => {
	it("必要な項目を含み、リンクとして働く文字を無効にする", async () => {
		const src = await put("c.xlsx", await chartBook());
		const r = await conv.run(job(src, { original: "trash" }), ui);
		const t = reportMarkdown([r]);
		for (const k of ["変換元", "変換先", "変換日時", "シート数", "行数", "列数", "画像数", "数式数", "更新したリンク", "元ファイル", "警告", "情報の保持状況"]) expect(t).toContain(k);
		expect(t).not.toMatch(/(?<!\\)\[\[/);
		const f = await saveReport(app as unknown as ObsidianApp, mergeSettings(null), [r]);
		expect(f.path).toMatch(/^変換レポート\/変換レポート_\d{4}-\d{2}-\d{2}_\d{6}\.md$/);
	});
});

describe("行をノートに変換", () => {
	it("型を保ったプロパティと.baseを作る", async () => {
		const table = await core.readRows(new TextEncoder().encode('品番,名称,備考: 注\n0012,ボルト,"a ""b"""\n0013,ボルト,\n'), "csv", "x", (await core.inspectExcel(new TextEncoder().encode("a\n1"), "csv", "x")).sheets[0].name);
		const o = { sheet: "一覧", folder: "部品", titleColumn: 1, columns: [0, 1, 2], createBase: true, existing: "skip" as const };
		const r = await rowsToNotes(app as unknown as ObsidianApp, table, o, new AbortController().signal, () => {});
		expect(r).toEqual({ created: 2, skipped: 0, base: "部品/一覧.base" });
		expect(text("部品/ボルト.md")).toBe('---\n"品番": "0012"\n"名称": "ボルト"\n"備考: 注": "a \\"b\\""\n---\n');
		expect(paths()).toContain("部品/ボルト_2.md");
		expect(text("部品/一覧.base")).toBe(baseText("部品", ["品番", "名称", "備考: 注"], [0, 1, 2], "一覧"));
		expect((await rowsToNotes(app as unknown as ObsidianApp, table, { ...o, createBase: false }, new AbortController().signal, () => {})).created).toBe(0);
	});
	it("見出しが空欄の列も、データがあれば残す", async () => {
		const csv = new TextEncoder().encode("Name,,Price\nWidget,Secret,5\n");
		const t = await core.readRows(csv, "csv", "x", (await core.inspectExcel(csv, "csv", "x")).sheets[0].name);
		expect(propertyNames(t.header)).toEqual(["Name", "列2", "Price"]);
		expect(t.rows[0].map((c) => c.text)).toEqual(["Widget", "Secret", "5"]);
	});
	it("列名の空欄と重複を区別する", () => expect(propertyNames(["a", "", "A"])).toEqual(["a", "列2", "A_2"]));
});

describe("名前とパス", () => {
	it("使えない文字・予約名・Vault外を処理する", () => {
		expect(safeName('a/b:c*?"<>|#^[x]')).toBe("a_b_c_________x_");
		expect(safeName("CON")).toBe("CON_");
		expect(safeName(" . ")).toBe("無題");
		expect(() => safeFolder("../外")).toThrow();
		expect(() => safeFolder("C:\\x")).toThrow();
		expect(safeFolder("/a//b/")).toBe("a/b");
	});
});
