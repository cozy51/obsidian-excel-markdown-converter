import { describe, expect, it } from "vitest";
import { back, cell, styleOf, toMd } from "./helpers/convert";
import { largeBook, richBook } from "./helpers/fixtures";
import * as pt from "./vendor/power-tables/cells";

const lines = async (): Promise<{ o: Awaited<ReturnType<typeof toMd>>; md: string[] }> => {
	const o = await toMd(await richBook());
	return { o, md: o.files[0].text.split("\n") };
};
const at = (md: string[], start: string, col: number): pt.CellTargetLoc => ({ line: md.findIndex((l) => l.startsWith(start)), col, expect: null });
function apply(md: string[], plan: pt.EditPlan | null): string[] {
	const out = [...md];
	for (const e of plan!.edits) if (e.kind !== "delete" && e.kind !== "insert") out[e.line] = e.text;
	for (const e of plan!.edits.filter((x) => x.kind === "delete" || x.kind === "insert").sort((a, b) => b.line - a.line)) out.splice(e.line, e.kind === "delete" ? 1 : 0, ...(e.kind === "insert" ? [e.text] : []));
	for (const e of pt.recalcDocument(out)) out[e.line] = e.text;
	return out;
}

/** Power Tables 1.60.0 の実コードで、変換後の表を読み取り・編集する。 */
describe("Power Tables互換性", () => {
	it("開いただけでは再計算によって1文字も変わらない", async () => {
		const { md } = await lines();
		expect(md.join("\n")).toContain('data-f="=SUM(C2:C5)"');
		expect(pt.recalcDocument(md)).toEqual([]);
	});

	it("Power Tablesが数式と解釈し得る文字列を、数式に変換させない", async () => {
		const o = await toMd(new TextEncoder().encode('項目,式\n例,"=SUM(A1:B2)"\n計,=1+1\n'), {}, "csv");
		expect(pt.recalcDocument(o.files[0].text.split("\n"))).toEqual([]);
		expect(cell((await back(o)).model, "部品管理表", "B2")).toMatchObject({ t: "s", v: "=SUM(A1:B2)" });
	});

	it("セルの編集で数式が再計算され、Excelに戻しても数式と書式が残る", async () => {
		const { o, md } = await lines();
		const edited = apply(md, pt.planSetCellValue(md, at(md, "| 0012345", 2), "10"));
		expect(edited.join("\n")).toContain(">1,200</span>");
		const { model } = await back(o, () => edited.join("\n"));
		expect(cell(model, "部品一覧", "D5")?.v).toBe(10);
		expect(cell(model, "部品一覧", "F5")).toMatchObject({ f: "D5*E5", v: 1200 });
		expect(cell(model, "部品一覧", "F9")).toMatchObject({ f: "SUM(F5:F8)", v: 4560 });
		expect(styleOf(model, cell(model, "部品一覧", "F9")).font?.bold).toBe(true);
	});

	it("行の追加・削除", async () => {
		const { o, md } = await lines();
		const added = apply(md, pt.planInsertRow(md, at(md, "| 0012345", 0), "below"));
		const a = (await back(o, () => added.join("\n"))).model;
		expect(cell(a, "部品一覧", "D10")?.f).toBe("SUM(D5:D9)");
		expect(cell(a, "部品一覧", "F7")?.f).toBe("D7*E7");
		const removed = apply(md, pt.planDeleteRow(md, at(md, "| 0012346", 0)));
		const d = (await back(o, () => removed.join("\n"))).model;
		expect(cell(d, "部品一覧", "D8")?.f).toBe("SUM(D5:D7)");
		expect(cell(d, "部品一覧", "F6")?.f).toBe("D6*E6");
	});

	it("列の追加・削除", async () => {
		const { o, md } = await lines();
		const added = apply(md, pt.planInsertColumn(md, at(md, "| 0012345", 1), "right"));
		const a = (await back(o, () => added.join("\n"))).model;
		expect(cell(a, "部品一覧", "G5")?.f).toBe("E5*F5");
		expect(cell(a, "集計 2026", "B2")?.f).toBe("部品一覧!G9");
		const removed = apply(md, pt.planDeleteColumn(md, at(md, "| 0012345", 5)));
		expect(cell((await back(o, () => removed.join("\n"))).model, "部品一覧", "F5")?.f).toBe("D5*E5");
	});

	it("並べ替え", async () => {
		const { o, md } = await lines();
		const sorted = apply(md, pt.planSort(md, at(md, "| 0012345", 3), "desc"));
		const { model } = await back(o, () => sorted.join("\n"));
		const rows = [5, 6, 7, 8, 9].map((r) => [cell(model, "部品一覧", `B${r}`)?.v, cell(model, "部品一覧", `F${r}`)?.f]);
		expect(rows[0]).toEqual(["A-004", "D5*E5"]);
		expect(rows).toContainEqual(["0012345", "D6*E6"]);
	});

	it("新しい数式と配色がExcelに反映される", async () => {
		const { o, md } = await lines();
		let edited = apply(md, pt.planSetCellValue(md, at(md, "| 合計", 3), '=IF(AVERAGE(D2:D5)>100,"高い","安い")'));
		edited = apply(edited, pt.planEdits(edited, at(edited, "| A-004", 1), { bg: "#FF0000", fg: "#FFFFFF" }, "cell"));
		const { model } = await back(o, () => edited.join("\n"));
		expect(cell(model, "部品一覧", "E9")).toMatchObject({ f: 'IF(AVERAGE(E5:E8)>100,"高い","安い")', v: "高い" });
		const s = styleOf(model, cell(model, "部品一覧", "C8"));
		expect(s.fill).toMatchObject({ fgColor: { argb: "FFFF0000" } });
		expect(s.font?.color?.argb).toBe("FFFFFFFF");
	});

	it("対応していない数式は埋め込まず、値を守る", async () => {
		const { md } = await lines();
		const text = md.join("\n");
		expect(text).toContain("| 総額 | 3840 |");
		expect(text).not.toContain("部品一覧!F9");
	});

	it("大きな表でも行・列の構造が一致する", async () => {
		const md = (await toMd(await largeBook(200))).files[0].text.split("\n");
		const g = pt.tableGrid(md, md.findIndex((l) => l.startsWith("| 列1")))!;
		expect(g.rows).toHaveLength(201);
		expect(g.rows.every((r) => r.length === 10)).toBe(true);
	});
});
