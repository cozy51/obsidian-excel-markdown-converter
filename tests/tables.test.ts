import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { mergeSettings } from "../src/settings";
import { back, cell, toMd } from "./helpers/convert";
import { tableBook } from "./helpers/table-book";

const part = (b: Uint8Array, p: string): string => strFromU8(unzipSync(b)[p]);

describe("Excelのテーブル機能", () => {
	it("スタイル・フィルター・計算列・集計行とテーマを復元する", async () => {
		const o = await toMd(await tableBook());
		expect(o.fidelity.filter((x) => x.kept < x.total)).toEqual([]);
		expect(o.fidelity.find((x) => x.label === "テーブル")?.total).toBe(1);
		const { model, out } = await back(o);
		expect(out.fidelity.filter((x) => x.kept < x.total)).toEqual([]);
		const [t] = model.sheets[0].extras.tables!;
		expect(t).toMatchObject({ name: "売上表", ref: "B2:D6", totals: true, columns: ["品名", "数量", "二倍"], style: { name: "TableStyleLight15", rows: true, cols: false } });
		expect(t.filter).not.toBeNull();
		const xml = part(out.bytes, "xl/tables/table1.xml");
		expect(xml).toContain('<autoFilter ref="B2:D5">');
		expect(xml).toContain("<calculatedColumnFormula>売上表[[#This Row],[数量]]*2</calculatedColumnFormula>");
		expect(xml).toContain('totalsRowLabel="集計"');
		expect(xml).toContain('totalsRowFunction="sum"');
		const sheet = part(out.bytes, "xl/worksheets/sheet1.xml");
		expect(sheet).toContain("<f>SUBTOTAL(109,売上表[数量])</f>");
		expect(sheet).toContain("<f>売上表[[#This Row],[数量]]*2</f>");
		expect(sheet).not.toContain("<autoFilter");
		expect(part(out.bytes, "xl/theme/theme1.xml")).toContain("游ゴシック");
	});

	it("Markdownで行と列を追加・見出しを変更すると、テーブルの範囲と列名も変わる", async () => {
		const o = await toMd(await tableBook((s) => s, false), { mode: "readable" });
		const { model, out } = await back(o, (md) => {
			const lines = md.split("\n");
			const at = lines.findIndex((l) => l.startsWith("|"));
			let last = at;
			while (lines[last + 1].startsWith("|")) last++;
			lines[at] = lines[at].replace("品名", "名称").replace(/\|$/, "| 備考 |");
			lines[at + 1] += "---|";
			for (let i = at + 2; i <= last; i++) lines[i] += " x |";
			lines.splice(last + 1, 0, "| ばね | 4 | 8 | y |");
			return lines.join("\n");
		});
		const [t] = model.sheets[0].extras.tables!;
		expect(t.ref).toBe("B2:E6");
		expect(t.columns).toEqual(["名称", "数量", "二倍", "備考"]);
		expect(cell(model, "売上", "B6")?.v).toBe("ばね");
		expect(cell(model, "売上", "D5")?.f).toBe("$C5*2");
		expect(out.fidelity.filter((x) => x.kept < x.total)).toEqual([]);
	});

	it("空欄や重複した見出しに名前を付け、データがなくなったテーブルは通常の表にする", async () => {
		const o = await toMd(await tableBook((s) => s, false), { mode: "readable" });
		const a = await back(o, (md) => md.replace("品名", "").replace("二倍", "数量"));
		expect(a.model.sheets[0].extras.tables![0].columns).toEqual(["列1", "数量", "数量2"]);
		expect(cell(a.model, "売上", "D2")?.v).toBe("数量2");
		const b = await back(o, (md) => md.split("\n").filter((l) => !/ボルト|ナット|座金/.test(l)).join("\n"));
		expect(b.model.sheets[0].extras.tables).toBeUndefined();
		expect(b.out.issues.some((i) => i.message.includes("通常の表"))).toBe(true);
	});

	it("絞り込み条件を保ち、フィルターのないテーブルにはフィルターを付けない", async () => {
		const cond = '<filterColumn colId="0"><filters><filter val="ボルト"/></filters></filterColumn>';
		const some = await back(await toMd(await tableBook((s) => s.replace(/(<autoFilter[^>]*>)[\s\S]*?(<\/autoFilter>)/, `$1${cond}$2`))));
		expect(part(some.out.bytes, "xl/tables/table1.xml")).toContain(cond);
		const none = await back(await toMd(await tableBook((s) => s.replace(/<autoFilter[\s\S]*?<\/autoFilter>/, ""))));
		expect(part(none.out.bytes, "xl/tables/table1.xml")).not.toContain("autoFilter");
	});

	it("真偽値を true と書いたテーブルも読み取る", async () => {
		const { model } = await back(await toMd(await tableBook((s) => s.replace('showRowStripes="1"', 'showRowStripes="true"'))));
		expect(model.sheets[0].extras.tables![0].style?.rows).toBe(true);
	});

	it("独自のテーブルスタイルは標準のスタイルに置き換えて知らせる", async () => {
		const { out } = await back(await toMd(await tableBook((s) => s.replace("TableStyleLight15", "自作"))));
		expect(part(out.bytes, "xl/tables/table1.xml")).toContain('name="TableStyleLight15"');
		expect(out.issues.some((i) => i.message.includes("独自に作成したテーブルスタイル"))).toBe(true);
	});
});

it("以前の版の設定が残っていても、変換レポートを自動で保存しない", () => {
	expect(mergeSettings({ report: "issues" } as never)).toMatchObject({ saveReport: "never" });
	expect(mergeSettings({ report: "issues" } as never)).not.toHaveProperty("report");
	expect(mergeSettings({ saveReport: "always" }).saveReport).toBe("always");
});
