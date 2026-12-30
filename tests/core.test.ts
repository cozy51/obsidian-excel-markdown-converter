import { fromMarkdown } from "mdast-util-from-markdown";
import { gfmTableFromMarkdown } from "mdast-util-gfm-table";
import { gfmTable } from "micromark-extension-gfm-table";
import { describe, expect, it } from "vitest";
import { fromPowerTables, hasExternalRef, mapFormula, toPowerTables } from "../src/core/formula";
import { escapeCell, escapeParagraph, parseInline } from "../src/core/inline";
import { alignTables } from "../src/core/align";
import { parseMarkdown } from "../src/core/md-parse";
import { splitRow } from "../src/core/table-scan";
import { resolveStructured } from "../src/core/read-excel";
import { SheetNamer } from "../src/core/sheet-name";
import { inferValue } from "../src/core/infer";
import { hash, isoDate } from "../src/core/values";

describe("エスケープ", () => {
	const alphabet = ["|", "\\", "*", "_", "`", "[", "]", "(", ")", "<", ">", "b", "br", "/", "&amp;", "&", "#", "$", "%", "%%", "=", "==", "~~", "^", "!", "\n", " ", "あ", "「", "」", "1", ".", "-", "+", ":", '"', "'", "http://a.b/c_d", "![[x.png]]", "[[a|b]]"];
	let seed = 42;
	const rnd = (n: number): number => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % n;

	it("任意の文字列が、エスケープと解析で元に戻る（ランダム5000件）", () => {
		for (let i = 0; i < 5000; i++) {
			const src = Array.from({ length: 1 + rnd(8) }, () => alphabet[rnd(alphabet.length)]).join("").replace(/^[ \t]+|[ \t]+$/g, "");
			const md = escapeCell(src);
			const back = parseInline(md);
			expect(back.text, `${JSON.stringify(src)} → ${md}`).toBe(src);
			expect(back.runs, md).toBeNull();
			expect(splitRow(`| ${md} | x |`), md).toEqual([md, "x"]);
		}
	});

	it("標準のMarkdownパーサーでも、余計な装飾にならず同じ文字列になる（ランダム2000件）", () => {
		for (let i = 0; i < 2000; i++) {
			const src = Array.from({ length: 1 + rnd(8) }, () => alphabet[rnd(alphabet.length)]).join("").replace(/\n/g, "").trim();
			if (!src) continue;
			const tree = fromMarkdown(`| a |\n|---|\n| ${escapeCell(src)} |`, { extensions: [gfmTable()], mdastExtensions: [gfmTableFromMarkdown()] });
			const table = tree.children[0];
			if (table.type !== "table") throw new Error("not a table");
			const nodes = table.children[1].children[0].children;
			expect(nodes.every((n) => n.type === "text"), `${src} → ${escapeCell(src)}`).toBe(true);
			expect(nodes.map((n) => ("value" in n ? n.value : "")).join("")).toBe(src);
		}
	});

	it("段落の行頭記号が見出しやリストにならない", () => {
		for (const s of ["# 見出し", "- 項目", "1. 手順", "1) 手順", "> 引用", "+ 追加", "---", "※注意"]) {
			const doc = parseMarkdown(escapeParagraph(s));
			expect(doc.sections[0].blocks).toHaveLength(1);
			expect(doc.sections[0].blocks[0]).toMatchObject({ kind: "text", full: s });
		}
	});
});

describe("型の推定", () => {
	it.each([
		["001", "s"], ["0", "n"], ["-12.50", "n"], ["1234567890123456", "s"], ["123456789012345", "n"], ["1e5", "s"], ["1-2", "s"], ["=SUM(A1)", "s"], ["+81-90", "s"],
		["2026-12-27", "d"], ["2026/2/30", "s"], ["2026/2/3", "d"], ["25:00", "s"], ["9:30", "d"], ["12.5%", "n"], ["¥1,200", "n"], ["1,23", "s"], ["TRUE", "b"], ["true", "s"], ["#N/A", "e"], ["-0", "s"], ["5 個", "s"],
	])("%s → %s", (src, t) => expect(inferValue(src).t).toBe(t));

	it("日付の変換", () => {
		expect(inferValue("2026-12-27").v).toBe(46383);
		expect(isoDate(46383.5)).toBe("2026-12-27 12:00");
		expect(isoDate(1.5, "[h]:mm")).toBe("36:00:00");
	});
});

describe("数式", () => {
	it("文字列リテラル・関数名・別シート参照を区別して移動する", () => {
		const f = mapFormula(`IF(A1="B2",SUM('My Sheet'!$A$1:B10),LOG10(A1))&シート!C3`, (r) => ({ ...r, r1: r.r1 + 1, r2: r.r2 + 1 }));
		expect(f).toBe(`IF(A2="B2",SUM('My Sheet'!$A$2:B11),LOG10(A2))&シート!C4`);
		expect(mapFormula("SUM(A:B)+SUM(1:2)", (r) => r)).toBe("SUM(A:B)+SUM(1:2)");
		expect(mapFormula("A1", () => null)).toBe("#REF!");
	});

	it("外部ブック参照を検出する", () => {
		expect(hasExternalRef("[1]Sheet1!A1")).toBe(true);
		expect(hasExternalRef("'[book.xlsx]S 1'!A1")).toBe(true);
		expect(hasExternalRef("Sheet1!A1")).toBe(false);
	});

	it("構造化参照をセル参照へ変換する", () => {
		const t = new Map([["売上", { name: "売上", ref: "B2:D6", header: true, totals: true, columns: ["月", "数量", "単価"], sheet: "S" }]]);
		expect(resolveStructured("SUM(売上[数量])", t, "S", 9, 1)).toBe("SUM($C$3:$C$5)");
		expect(resolveStructured("売上[[#This Row],[数量]]*売上[@単価]", t, "S", 4, 5)).toBe("$C4*$D4");
		expect(resolveStructured("SUM(売上[[数量]:[単価]])", t, "他", 4, 5)).toBe("SUM(S!$C$3:$D$5)");
		expect(resolveStructured("SUM(売上[なし])", t, "S", 4, 5)).toBeNull();
	});

	it("Power Tables形式へは、安全に再計算できる場合だけ変換する", () => {
		const coords = { sheet: "S", row: new Map([[4, 1], [5, 2], [6, 3]]), col: new Map([[2, 1], [3, 2]]), readable: () => true, hasValue: () => false };
		expect(toPowerTables("SUM(B5:C5)", coords, [6, 3])).toBe("=SUM(A2:B2)");
		expect(toPowerTables('IF(B5>1,"a","b")', coords, [6, 3])).toBe("=IF(A2>1,'a','b')");
		for (const f of ["TODAY()", "他!B5", "SUM(B5:B9)", "OFFSET(B5,1,1)", "総額*2", "SUM(C5:C6)", "SUM(B:B)"]) expect(toPowerTables(f, coords, [6, 3]), f).toBeNull();
	});

	it("Power Tables形式から戻す", () => {
		expect(fromPowerTables("=SUM(B2:B3)", [5, 6, 8, 9], [2, 4], [9, 4])).toBe("SUM(D6:D8)");
		expect(fromPowerTables("=AVG(A:A)&'x'", [5, 6, 7], [2, 3], [7, 3])).toBe('AVERAGE(B5:B7)&"x"');
		expect(fromPowerTables("=SPARKLINE(A1:A2)", [1, 2], [1, 2], [1, 2])).toBeNull();
		expect(fromPowerTables("=SUM(B:B)", [1, 2], [1, 2], [2, 2])).toBeNull();
		expect(fromPowerTables("=XLOOKUP(A1,A1:A2,A1:A2)", [1, 2], [1, 2], [1, 2])).toMatch(/^_xlfn\.XLOOKUP/);
	});
});

describe("行・列の照合", () => {
	const h = (rows: string[]): string[][] => rows.map((r) => r.split(",").map(hash));
	const base = ["番号,名称,数", "1,A,x", "2,B,y", "3,C,z", "4,D,w"];
	const run = (cur: string[], old = base): ReturnType<typeof alignTables> => alignTables(h(old), h(cur), hash(""));

	it("変更なし", () => expect(run(base).identical).toBe(true));
	it("行の挿入・削除", () => {
		expect(run(["番号,名称,数", "1,A,x", "9,Z,q", "2,B,y", "3,C,z", "4,D,w"]).rows).toEqual([0, 1, -1, 2, 3, 4]);
		expect(run(["番号,名称,数", "1,A,x", "4,D,w"]).rows).toEqual([0, 1, 4]);
	});
	it("行の移動", () => expect(run(["番号,名称,数", "4,D,w", "1,A,x", "2,B,y", "3,C,z"])).toMatchObject({ rows: [0, 4, 1, 2, 3], reordered: true }));
	it("列の移動と名称変更", () => {
		expect(run(["名称,番号,数", "A,1,x", "B,2,y", "C,3,z", "D,4,w"]).cols).toEqual([1, 0, 2]);
		expect(run(["番号,品名,数", "1,A,x", "2,B,y", "3,C,z", "4,D,w"]).cols).toEqual([0, 1, 2]);
	});
	it("挿入と編集が同時にあり特定できない行は対応付けない", () => {
		const r = run(["番号,名称,数", "1,A,x", "7,P,p", "8,Q,q", "9,R,r", "4,D,w"]);
		expect(r.rows).toEqual([0, 1, -1, -1, -1, 4]);
	});
	it("空行を根拠に対応付けない", () => expect(run(["番号,名称,数", "1,A,x", ",,", "2,B,y", "3,C,z", "4,D,w"]).rows).toEqual([0, 1, -1, 2, 3, 4]));
});

it("シート名の制限", () => {
	const n = new SheetNamer();
	expect(n.name("a/b:c*[d]?")).toBe("a_b_c__d__");
	expect(n.name("表")).toBe("表");
	expect(n.name("表")).toBe("表 (2)");
	expect(n.name("あ".repeat(40))).toHaveLength(31);
	expect(n.name("あ".repeat(40))).toBe("あ".repeat(27) + " (2)");
	expect(n.name("  ")).toBe("Sheet");
	expect(n.name("History")).toBe("History_");
});

it("長い表・コードブロックを省略解析しても内容は欠けない", () => {
	const rows = Array.from({ length: 30 }, (_, i) => `| ${i} | x |`);
	const doc = parseMarkdown(["前文", "| a | b |", "|---|---|", ...rows, "", "```", ...rows, "```", "後文", "", "- | x |", "| y |", "# 終わり"].join("\n"));
	expect(doc.tables).toHaveLength(1);
	expect(doc.tables[0].rows).toHaveLength(31);
	expect(doc.tables[0].rows[30]).toEqual(["29", "x"]);
	const blocks = doc.sections[0].blocks;
	expect(blocks.map((b) => b.kind)).toEqual(["text", "table", "text", "text", "text"]);
	expect(blocks[2]).toMatchObject({ code: true, full: rows.join("\n") });
});
