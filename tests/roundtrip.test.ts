import { inspectExcel } from "../src/core/engine";
import { lightPlan } from "../src/core/types";
import { unzipSync, zipSync } from "fflate";
import { readFileSync } from "node:fs";
import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { readExcel } from "../src/core/read-excel";
import type { FidelityItem } from "../src/core/types";
import { compareWorkbooks } from "../src/core/verify";
import { back, cell, styleOf, toMd } from "./helpers/convert";
import { chartBook, gridBook, legacyBook, richBook, simpleBook } from "./helpers/fixtures";

const lossy = (f: FidelityItem[]): string[] => f.filter((x) => x.kept < x.total).map((x) => `${x.label} ${x.kept}/${x.total} ${x.samples.join(" ")}`);

describe("大きいブック", () => {
	it("自動で分割して軽くし、シートごとに数式と書式を戻せる", async () => {
		const wb = new ExcelJS.Workbook();
		for (const name of ["甲", "乙"]) {
			const s = wb.addWorksheet(name);
			for (let r = 1; r <= 300; r++) for (let c = 1; c <= 10; c++) {
				const x = s.getCell(r, c);
				x.value = c === 10 && r > 1 ? { formula: `B${r}*2`, result: r * 2 } : c === 2 && r > 1 ? r : `値${r}-${c}`;
				x.font = { color: { argb: "FF0070C0" } };
			}
		}
		const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
		const o = await toMd(bytes);
		expect(o.files.map((f) => f.sheet)).toEqual(["甲", "乙"]);
		expect(o.files.every((f) => !f.text.includes("<span"))).toBe(true);
		const { model } = await back(o);
		expect(cell(model, "甲", "J5")).toMatchObject({ f: "B5*2", v: 10 });
		expect(styleOf(model, cell(model, "甲", "A5")).font?.color?.argb).toBe("FF0070C0");
		const heavy = await toMd(bytes, { lightenLarge: false });
		expect(heavy.files).toHaveLength(1);
		expect(heavy.files[0].text).toContain("<span");
	});
});

describe("Excel → Markdown", () => {
	it("依頼書の例と同じ標準Markdownになる", async () => {
		const o = await toMd(await simpleBook(), { addProperties: false });
		expect(o.files[0].text).toBe(
			"# 部品管理表\n\n## 部品一覧\n\n| 品番 | 名称 | 数量 |\n|---|---|---:|\n| A001 | ボルト | 4 |\n| A002 | ナット | 8 |\n\n## 改訂履歴\n\n| 日付 | 改訂内容 |\n|---|---|\n| 2026-12-27 | 新規作成 |\n"
		);
	});

	it("先頭ゼロ・長い番号・改行・特殊文字を保つ", async () => {
		const t = (await toMd(await richBook())).files[0].text;
		expect(t).toContain("| 0012345 |");
		expect(t).toContain("| 12345678901234567890 |");
		expect(t).toContain("1行目<br>2行目");
		expect(t).toContain("ナット \\| M6");
		expect(t).toContain("\\*重要\\* \\#注意 \\<b>タグ\\</b> \\$5 と \\$6");
	});

	it("シートの順序を保ち、1シート内の複数の表を分ける", async () => {
		const t = (await toMd(await richBook())).files[0].text;
		expect([...t.matchAll(/^## (.*)$/gm)].map((m) => m[1])).toEqual(["部品一覧", "集計 2026", "空白", "非表示マスタ"]);
		expect(t).toContain("2つ目の表\n\n| 区分 | 件数 |");
	});

	it("対象シートの選択とファイル分割", async () => {
		const o = await toMd(await richBook(), { sheets: ["集計 2026", "非表示マスタ"], layout: "split" });
		expect(o.files.map((f) => f.sheet)).toEqual(["集計 2026", "非表示マスタ"]);
		expect(o.files[1].text).not.toContain("集計");
		expect((JSON.parse(o.meta!) as { sheets: unknown[] }).sheets).toHaveLength(2);
	});

	it("読みやすさ優先ではHTMLを含まない表になり、それでも完全に復元できる", async () => {
		const src = await richBook();
		const o = await toMd(src, { mode: "readable" });
		expect(o.files[0].text).not.toMatch(/<span|<u>|\*\*3,840/);
		const b = await back(o);
		expect(lossy(compareWorkbooks((await readExcel(src, "xlsx", "x")).model, b.model))).toEqual([]);
	});

	it("結合に覆われた列を省き、方眼紙形式でも読める表にする", async () => {
		const t = (await toMd(await gridBook())).files[0].text;
		expect(t).toContain("申請書\n\n| 氏名 | 山田 太郎 |\n|---|---|\n| 部署 | 設計課 |\n| 理由 | 出張のため |");
	});

	it("グラフ・図形・マクロを検出し、情報を記録して警告する", async () => {
		const o = await toMd(await chartBook());
		expect(o.files[0].text).toContain("棒グラフ「売上推移」");
		expect(o.files[0].text).toContain("注記: 税抜&概算");
		const critical = o.issues.filter((i) => i.level === "critical").map((i) => i.message).join("\n");
		expect(critical).toMatch(/VBA/);
		expect(critical).toMatch(/グラフ 1 件/);
		expect(critical).toMatch(/図形 1 件/);
		expect(o.images).toHaveLength(1);
	});

	it("非表示の行・列・シートを本文から除いても、Excelへ戻すと復元される", async () => {
		const src = await richBook();
		const o = await toMd(src, { includeHiddenCells: false, includeHiddenSheets: false });
		expect(o.files[0].text).not.toContain("座金");
		expect(o.files[0].text).not.toContain("単価");
		expect(o.files[0].text).not.toContain("非表示マスタ");
		const b = await back(o);
		expect(lossy(compareWorkbooks((await readExcel(src, "xlsx", "x")).model, b.model))).toEqual([]);
	});

	it("xlsとcsvを読み取れる", async () => {
		const xls = await toMd(legacyBook(), {}, "xls");
		expect(xls.files[0].text).toContain("| 001 | 4 |");
		const m = (await back(xls)).model;
		expect(cell(m, "旧形式", "C2")?.v).toBe(10);
		expect(m.sheets[0].merges).toEqual([[2, 3, 3, 3]]);
		// Shift_JIS: "品番,数量\r\n007,\"1,200\"\r\n"
		const sjis = new Uint8Array([0x95, 0x69, 0x94, 0xd4, 0x2c, 0x90, 0x94, 0x97, 0xca, 13, 10, ...new TextEncoder().encode('007,"1,200"\r\n')]);
		const csv = await toMd(sjis, {}, "csv", "在庫");
		expect(csv.files[0].text).toContain("| 品番 | 数量 |\n|---|---:|\n| 007 | 1,200 |");
	});

	it("表計算ソフトが保存したxlsから、数式・コメント・リンクも読み取れる", async () => {
		const src = new Uint8Array(readFileSync(new URL("./fixtures/旧形式_LibreOffice作成.xls", import.meta.url)));
		const m = (await back(await toMd(src, {}, "xls"))).model;
		expect(cell(m, "部品一覧", "F9")).toMatchObject({ f: "SUM(F5:F8)", v: 3840 });
		expect(cell(m, "部品一覧", "H9")?.f).toBe('IF(F9>1000,"高額","少額")');
		expect(cell(m, "部品一覧", "B5")?.note).toBe("在庫を確認すること");
		expect(cell(m, "部品一覧", "H8")?.link).toContain("https://example.com/");
		expect(m.sheets[3].state).toBe("hidden");
	});

	it("壊れたファイルは分かりやすいエラーになる", async () => {
		await expect(toMd(new Uint8Array([1, 2, 3]))).rejects.toThrow(/開けません/);
		await expect(toMd(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2]))).rejects.toThrow(/パスワード/);
	});
});

describe("Excel → Markdown → Excel", () => {
	for (const [name, make] of Object.entries({ simpleBook, richBook, gridBook })) {
		it(`${name}: 実ファイルの往復で全項目が一致する`, async () => {
			const src = await make();
			const o = await toMd(src);
			expect(lossy(o.fidelity)).toEqual([]);
			const b = await back(o);
			const original = (await readExcel(src, "xlsx", "x")).model;
			expect(lossy(compareWorkbooks(original, b.model))).toEqual([]);
			expect(b.model.names).toEqual(original.names);
		});
	}

	it("結果が 0・FALSE・空文字の数式も区別して往復できる", async () => {
		const wb = new ExcelJS.Workbook();
		const ws = wb.addWorksheet("S");
		ws.addRow(["a", "b", "c", "d"]);
		ws.getCell("A2").value = { formula: "1-1", result: 0 };
		ws.getCell("B2").value = { formula: "1=2", result: false };
		ws.getCell("C2").value = { formula: 'IF(1=1,"","x")', result: "" };
		ws.getCell("D2").value = 1;
		for (let r = 3; r < 40; r++) ws.getCell(r, 3).value = { formula: `IF(D${r}="","",D${r})`, result: "" };
		const src = new Uint8Array(await wb.xlsx.writeBuffer());
		const o = await toMd(src);
		expect(o.files[0].text.split("\n").filter((l) => l.startsWith("|"))).toHaveLength(3);
		expect(o.files[0].text).toMatch(/\| .*0.* \| FALSE \| {2}\| 1 \|/);
		const { model } = await back(o);
		expect(lossy(compareWorkbooks((await readExcel(src, "xlsx", "x")).model, model))).toEqual([]);
		expect(cell(model, "S", "C39")?.f).toBe('IF(D39="","",D39)');
	});

	it("グラフと図形以外は保持される", async () => {
		const src = await chartBook();
		const b = await back(await toMd(src));
		expect(lossy(compareWorkbooks((await readExcel(src, "xlsx", "x")).model, b.model)).map((x) => x.split(" ")[0])).toEqual(["グラフ", "図形"]);
	});
});

describe("Markdownを編集してからの復元", () => {
	const edit = async (fn: (md: string) => string) => back(await toMd(await richBook()), fn);

	it("値の編集: 書式を保ち、数式は再計算の対象として残る", async () => {
		const { model } = await edit((t) => t.replace("| ボルト M6×20 | 4 | 120 |", "| ボルト M8 | 40 | 1,250 |"));
		expect(cell(model, "部品一覧", "C5")?.v).toBe("ボルト M8");
		expect(cell(model, "部品一覧", "D5")).toMatchObject({ t: "n", v: 40 });
		expect(cell(model, "部品一覧", "E5")).toMatchObject({ t: "n", v: 1250 });
		expect(styleOf(model, cell(model, "部品一覧", "E5")).numFmt).toBe("#,##0");
		expect(cell(model, "部品一覧", "F5")?.f).toBe("D5*E5");
	});

	it("行の追加: 以降の行・数式・結合・画像・別シートの参照が正しく移動する", async () => {
		const { model } = await edit((t) => t.replace("| 0012346 |", "| 0099999 | 追加品 | 1 | 10 | 10 | 2027-03-01 | 新規 |\n| 0012346 |"));
		const s = "部品一覧";
		expect(cell(model, s, "B6")).toMatchObject({ t: "s", v: "0099999" });
		expect(cell(model, s, "B7")?.v).toBe("0012346");
		expect(cell(model, s, "F7")?.f).toBe("D7*E7");
		expect(cell(model, s, "D10")?.f).toBe("SUM(D5:D9)");
		expect(cell(model, "集計 2026", "B2")?.f).toBe("部品一覧!F10");
		const sheet = model.sheets[0];
		expect(sheet.merges).toContainEqual([10, 2, 10, 3]);
		expect(sheet.rowDims.get(8)?.hidden).toBe(true);
		expect(sheet.rowDims.get(7)?.hidden).toBeUndefined();
		expect(sheet.images[0].from.row).toBe(11);
		expect(sheet.extras.autoFilter).toBe("B4:H9");
		expect(sheet.extras.conditional?.[0].ref).toBe("D5:D9");
		expect(model.names).toEqual([{ name: "総額", ranges: ["'部品一覧'!$F$10"] }]);
		expect(cell(model, s, "B5")?.note).toBe("在庫を確認すること");
	});

	it("行の削除: 参照が縮み、削除した行の書式やコメントは残らない", async () => {
		const { model } = await edit((t) => t.replace(/^\| 0012345 .*\n/m, ""));
		expect(cell(model, "部品一覧", "B5")).toMatchObject({ v: "0012346" });
		expect(cell(model, "部品一覧", "B5")?.note).toBeUndefined();
		expect(cell(model, "部品一覧", "D8")?.f).toBe("SUM(D5:D7)");
		expect(model.sheets[0].rowDims.get(5)?.h).toBeUndefined();
	});

	it("行の並べ替え: 書式・コメント・数式が行と一緒に移動する", async () => {
		const { model } = await edit((t) => {
			const lines = t.split("\n");
			const a = lines.findIndex((l) => l.startsWith("| 0012345"));
			const b = lines.findIndex((l) => l.startsWith("| A-004"));
			[lines[a], lines[b]] = [lines[b], lines[a]];
			return lines.join("\n");
		});
		expect(cell(model, "部品一覧", "B8")).toMatchObject({ v: "0012345", note: "在庫を確認すること" });
		expect(cell(model, "部品一覧", "F8")?.f).toBe("D8*E8");
		expect(cell(model, "部品一覧", "H5")?.link).toContain("example.com");
		expect(model.sheets[0].rowDims.get(8)?.h).toBe(40);
	});

	it("列の追加と削除", async () => {
		const onlyTable = (t: string, fn: (cells: string[]) => string[]): string =>
			t.split("\n").map((l) => (/^\| (品番|0012|1234|A-004|合計)/.test(l) || l === "|---|---|---:|---:|---:|---|---|" ? `|${fn(l.replace(/\\\|/g, "\uE010").split("|").slice(1, -1)).join("|")}|`.replace(/\uE010/g, "\\|") : l)).join("\n");
		const add = await edit((t) => onlyTable(t, (c) => [c[0], c[1], /^---/.test(c[0]) ? "---" : c[0].includes("品番") ? " 材質 " : " SUS ", ...c.slice(2)]));
		expect(cell(add.model, "部品一覧", "D4")?.v).toBe("材質");
		expect(cell(add.model, "部品一覧", "G5")?.f).toBe("E5*F5");
		expect(add.model.sheets[0].colDims.get(6)?.hidden).toBe(true);
		expect(cell(add.model, "集計 2026", "B2")?.f).toBe("部品一覧!G9");
		const del = await edit((t) => onlyTable(t, (c) => c.filter((_, i) => i !== 6)));
		expect(cell(del.model, "部品一覧", "H5")).toBeUndefined();
		expect(cell(del.model, "部品一覧", "F5")?.f).toBe("D5*E5");
	});

	it("見出し名の変更はシート名と他シートの数式に反映される", async () => {
		const { model } = await edit((t) => t.replace("## 部品一覧", "## 部品 (最新)"));
		expect(model.sheets.map((s) => s.name)).toEqual(["部品 (最新)", "集計 2026", "空白", "非表示マスタ"]);
		expect(cell(model, "集計 2026", "B2")?.f).toBe("'部品 (最新)'!F9");
	});

	it("全面的に書き換えた行には、元の書式・数式を適用しない", async () => {
		const { model, out } = await edit((t) => t.replace(/^\| 0012346 .*\n^\| 12345.*\n/m, "| X | x | 1 | 1 | 1 | x | x |\n| Y | y | 2 | 2 | 2 | y | y |\n| Z | z | 3 | 3 | 3 | z | z |\n"));
		expect(cell(model, "部品一覧", "F6")?.f).toBeUndefined();
		expect(cell(model, "部品一覧", "C6")?.v).toBe("x");
		expect(styleOf(model, cell(model, "部品一覧", "C6")).font?.italic).toBeUndefined();
		expect(cell(model, "部品一覧", "D10")?.f).toBe("SUM(D5:D9)");
		expect(out.issues.some((i) => i.level === "critical")).toBe(false);
	});

	it("数式セルの値を直接書き換えると、値として扱い警告する", async () => {
		const { model, out } = await edit((t) => t.replace(/<span class="ptb" data-f="=C2\*D2"[^>]*>480<\/span>/, "999"));
		expect(cell(model, "部品一覧", "F5")).toMatchObject({ v: 999 });
		expect(cell(model, "部品一覧", "F5")?.f).toBeUndefined();
		expect(out.issues.map((i) => i.message).join()).toMatch(/数式セル 1 件/);
	});

	it("本文の追記と、削除した表・画像", async () => {
		const { model, out } = await edit((t) => t.replace("2つ目の表\n\n| 区分 | 件数 |\n|---|---:|\n| 甲 | 3 |", "追記した説明").replace(/!\[\[\uE000img1.*\]\]/, ""));
		const texts = [...model.sheets[1].rows.values()].flatMap((r) => [...r.values()].map((c) => c.v));
		expect(texts).toContain("追記した説明");
		expect(texts).not.toContain("区分");
		expect(model.sheets[0].images).toHaveLength(1);
		expect(out.issues.map((i) => i.message).join()).toMatch(/画像 1 件/);
	});

	it("補助メタデータが壊れていても、値は変換できる", async () => {
		const o = await toMd(await simpleBook());
		for (const meta of ["{", '{"format":"excel-markdown-converter","version":99}', '{"format":"excel-markdown-converter","version":1}']) {
			const b = await back({ ...o, meta });
			expect(cell(b.model, "部品一覧", "A2")?.v).toBe("A001");
			expect(b.out.issues.some((i) => i.level === "critical" && i.message.includes("補助メタデータ"))).toBe(true);
		}
	});
});

describe("実際の帳票に多い構成", () => {
	/** 入力済み5行の下に、連番と判定式だけのひな形が200行続くシート */
	async function template(): Promise<Uint8Array> {
		const wb = new ExcelJS.Workbook();
		const s = wb.addWorksheet("台帳");
		s.addRow(["No.", "品番", ...Array.from({ length: 30 }, (_, i) => `判定${i + 1}`)]);
		for (let r = 2; r <= 206; r++) {
			s.getCell(r, 1).value = r - 1;
			if (r <= 6) s.getCell(r, 2).value = `P${r}`;
			for (let c = 3; c <= 32; c++) s.getCell(r, c).value = { formula: `IF(B${r}="",0,1)`, result: r <= 6 ? 1 : 0 };
		}
		s.getCell("AH1").value = { formula: "COUNTIF(B2:B206,\"P*\")", result: 5 };
		return new Uint8Array(await wb.xlsx.writeBuffer());
	}

	it("大きいブックでは入力待ちのひな形の行を本文から省き、Excelへ戻すと復元する", async () => {
		const o = await toMd(await template());
		expect(o.files).toHaveLength(1);
		expect(o.files[0].text).toContain("P6");
		expect(o.files[0].text.split("\n").filter((l) => l.startsWith("|")).length).toBeLessThan(10);
		expect(o.issues.some((i) => i.message.includes("ひな形"))).toBe(true);
		expect(o.fidelity.filter((x) => x.kept < x.total)).toEqual([]);
		const { model } = await back(o);
		expect(cell(model, "台帳", "A206")?.v).toBe(205);
		expect(cell(model, "台帳", "C206")?.f).toBe('IF(B206="",0,1)');
		expect(cell(model, "台帳", "AH1")?.f).toBe('COUNTIF(B2:B206,"P*")');
	});

	it("行ごとに結果が変わる計算の行は省かない", async () => {
		const wb = new ExcelJS.Workbook();
		const s = wb.addWorksheet("計算");
		for (let r = 1; r <= 300; r++) for (let c = 1; c <= 20; c++) s.getCell(r, c).value = c === 1 ? r : { formula: `A${r}*${c}`, result: r * c };
		const o = await toMd(new Uint8Array(await wb.xlsx.writeBuffer()));
		expect(o.files[0].text.split("\n").filter((l) => l.startsWith("|")).length).toBe(301);
	});

	it("拡張子が.tmpの画像も、内容から形式を判定して元の位置に戻す", async () => {
		const zip = unzipSync(await richBook());
		const out: Record<string, Uint8Array> = {};
		for (const [k, v] of Object.entries(zip)) {
			if (/\.rels$/.test(k)) out[k] = new TextEncoder().encode(new TextDecoder().decode(v).replace(/\.png"/g, '.tmp"'));
			else out[k.replace(/(xl\/media\/.*)\.png$/, "$1.tmp")] = v;
		}
		const types = new TextDecoder().decode(out["[Content_Types].xml"]);
		out["[Content_Types].xml"] = new TextEncoder().encode(types.replace(/Extension="png"/, 'Extension="tmp"'));
		const o = await toMd(zipSync(out));
		expect(o.images.map((i) => i.ext)).toEqual(["png", "png"]);
		expect(o.fidelity.filter((x) => x.kept < x.total)).toEqual([]);
	});

	it("セルの先頭と末尾の全角スペースを残す", async () => {
		const wb = new ExcelJS.Workbook();
		wb.addWorksheet("A").addRows([["a", "b"], ["値　", "　字下げ"]]);
		const { model } = await back(await toMd(new Uint8Array(await wb.xlsx.writeBuffer())));
		expect(cell(model, "A", "A2")?.v).toBe("値　");
		expect(cell(model, "A", "B2")?.v).toBe("　字下げ");
	});
});

it("確認画面で予告する分割と、実際の分割が一致する", async () => {
	const wb = new ExcelJS.Workbook();
	for (const n of ["A", "B"]) {
		const s = wb.addWorksheet(n);
		for (let r = 1; r <= 100; r++) {
			s.getCell(r, 1).value = `x${r}`;
			s.getCell(r, 26).value = `z${r}`;
		}
	}
	const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
	const { sheets } = await inspectExcel(bytes, "xlsx", "a");
	expect(lightPlan(sheets, true)).toEqual({ light: true, split: true });
	expect((await toMd(bytes)).files).toHaveLength(2);
	expect(lightPlan(sheets.slice(0, 1), true).split).toBe(false);
});
