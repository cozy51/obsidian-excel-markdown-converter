import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { back, cell, fromMd, styleOf, toMd } from "./helpers/convert";
import { RED, largeBook } from "./helpers/fixtures";

const NOTE = readFileSync(new URL("./fixtures/サンプル.md", import.meta.url), "utf8");

describe("Markdown → Excel", () => {
	it("H2ごとにシートを作り、説明文と複数の表を出力する", async () => {
		const { model, out } = await fromMd(NOTE, {}, new Map([["図.png", { ext: "png", bytes: RED }]]));
		expect(model.sheets.map((s) => s.name)).toEqual(["部品管理", "部品一覧", "改訂履歴", "とても長いシート名は三十一文字までに切り詰められることを確認す"]);
		expect(cell(model, "部品一覧", "A1")?.v).toBe("在庫の一覧です。詳細は 手順書 を参照。");
		expect(cell(model, "部品一覧", "A3")).toMatchObject({ t: "s", v: "0012" });
		expect(cell(model, "部品一覧", "C3")).toMatchObject({ t: "n", v: 1200 });
		expect(cell(model, "部品一覧", "D3")).toMatchObject({ t: "d", v: 46383 });
		expect(cell(model, "部品一覧", "B3")?.v).toBe("ボルト\n(M6)");
		expect(cell(model, "部品一覧", "B4")).toMatchObject({ v: "ナット", link: "https://example.com/n" });
		expect(cell(model, "部品一覧", "E3")).toMatchObject({ t: "s", v: "=SUM(A1:A2)" });
		expect(cell(model, "部品一覧", "E3")?.f).toBeUndefined();
		expect(styleOf(model, cell(model, "部品一覧", "A2")).font?.bold).toBe(true);
		expect(model.sheets[1].extras.autoFilter).toBe("A2:E4");
		expect(model.sheets[1].images).toHaveLength(1);
		expect(model.sheets[1].colDims.get(2)!.w).toBeGreaterThanOrEqual(8);
		expect(model.sheets[2].rows.size).toBeGreaterThan(5);
		expect(out.issues.some((i) => i.level === "critical" && i.message.includes("プロパティ"))).toBe(true);
		expect(out.issues.some((i) => i.message.includes("内部リンク 1 件"))).toBe(true);
	});

	it("コードブロック内の表をデータとして扱わない", async () => {
		const { model } = await fromMd("## A\n\n```\n| x | y |\n|---|---|\n| 1 | 2 |\n```\n\n| a |\n|---|\n| 1 |\n", { includeText: false });
		expect(cell(model, "A", "A1")?.v).toBe("a");
		expect(model.sheets[0].rows.size).toBe(2);
	});

	it("テーブルごと・1シート・指定テーブルのみ", async () => {
		const per = await fromMd(NOTE, { sheetMode: "table", includeText: false });
		expect(per.model.sheets.map((s) => s.name)).toEqual(["部品一覧", "改訂履歴", "承認", "とても長いシート名は三十一文字までに切り詰められることを確認す"]);
		expect(per.out.issues.some((i) => i.level === "critical" && i.message.includes("本文"))).toBe(true);
		const one = await fromMd(NOTE, { sheetMode: "single" });
		expect(one.model.sheets).toHaveLength(1);
		const pick = await fromMd(NOTE, { tables: [1], includeText: false });
		expect(pick.model.sheets.map((s) => s.name)).toEqual(["改訂履歴"]);
	});

	it("Power Tablesの数式は、メタデータがなくても数式になる", async () => {
		const { model } = await fromMd('| a | b |\n|---|---|\n| 1 | <span class="ptb" data-f="=A2*2" style="background:#FF0">2</span> |\n');
		expect(cell(model, "ノート", "B2")).toMatchObject({ f: "A2*2", v: 2 });
		expect(styleOf(model, cell(model, "ノート", "B2")).fill).toMatchObject({ fgColor: { argb: "FFFFFF00" } });
	});

	it("書式設定をオフにできる", async () => {
		const { model } = await fromMd("| a |\n|---|\n| 1 |", { borders: false, emphasizeHeader: false, freezeHeader: false, autoFilter: false, autoWidth: false });
		expect(styleOf(model, cell(model, "ノート", "A1")).font?.bold).toBeUndefined();
		expect(styleOf(model, cell(model, "ノート", "A1")).border).toBeUndefined();
		expect(model.sheets[0].extras.autoFilter).toBeUndefined();
		expect(model.sheets[0].colDims.size).toBe(0);
	});

	it("表がなければエラー、画像が見つからなければ重大な警告", async () => {
		await expect(fromMd("本文だけ", { includeText: false })).rejects.toThrow(/変換できる表/);
		const { out } = await fromMd("| a |\n|---|\n| ![[無い.png]] |");
		expect(out.issues.some((i) => i.level === "critical" && i.message.includes("無い.png"))).toBe(true);
	});
});

it("大容量ファイル（2万行×10列）を往復できる", async () => {
	const t0 = performance.now();
	const o = await toMd(await largeBook(20000));
	const t1 = performance.now();
	expect(o.fidelity.every((f) => f.kept === f.total)).toBe(true);
	const { model } = await back(o);
	console.log(`2万行×10列: Excel→Markdown ${Math.round(t1 - t0)}ms（生成含む）, Markdown→Excel ${Math.round(performance.now() - t1)}ms（検証含む）, 本文 ${(o.files[0].text.length / 1e6).toFixed(1)}M文字`);
	expect(cell(model, "大量データ", "A20001")?.v).toBe("P0020000");
}, 120000);
