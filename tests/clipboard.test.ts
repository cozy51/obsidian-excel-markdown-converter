// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { beforeEach, describe, expect, it, vi } from "vitest";
import type { Editor } from "obsidian";
import { isFormulaLike, plainCell, tablesToClipboard } from "../src/clipboard/to-excel";
import { type ClipboardContent, type TableOptions, detectTable, gridToMarkdown, readTables } from "../src/clipboard/to-markdown";
import { insertPlace, insertTable, selectedTables } from "../src/clipboard/editor";
import { ClipboardFeature } from "../src/clipboard/feature";
import { parseCsv, parseTsv, toTsv } from "../src/core/delimited";
import { displayWidth } from "../src/core/md-table";
import { hasMarkdownTable, isLiteralBlock, tableAt } from "../src/core/table-scan";
import { DEFAULT_CLIPBOARD, type PluginSettings, mergeSettings } from "../src/settings";
import { EXCEL, GOOGLE, excelHtml } from "./helpers/clipboard-fixtures";
import { CmEditor } from "./helpers/cm-editor";

vi.mock("obsidian", () => import("./helpers/obsidian-browser"));

const OPTIONS: TableOptions = { ...DEFAULT_CLIPBOARD, mergedCells: "topleft" };
const clip = (text: string, html = ""): ClipboardContent => ({ text, html });
const auto = (c: ClipboardContent, plainOnly = false): string | null => {
	const g = detectTable(c, plainOnly, "topleft");
	return g && gridToMarkdown(g, OPTIONS).join("\n");
};
const explicit = (c: ClipboardContent, o: Partial<TableOptions> = {}): string => readTables(c, o.mergedCells ?? "topleft").map((g) => gridToMarkdown(g, { ...OPTIONS, ...o }).join("\n")).join("\n\n");
const editor = (text: string): { ed: Editor; cm: CmEditor } => {
	const cm = new CmEditor(text);
	return { ed: cm as unknown as Editor, cm };
};

// jsdomにはない、文字の位置を測るAPI
Range.prototype.getClientRects = () => [] as unknown as DOMRectList;
beforeEach(() => document.body.replaceChildren());

describe("表計算ソフトからの貼り付け", () => {
	it("Excel: 改行・パイプ・先頭ゼロ・数値・日付・空白セルを表示どおりに変換し、列幅用の非表示行を除く", () => {
		expect(auto(EXCEL)).toBe([
			"| 品番 | 名称 | 数量 | 日付 |",
			"|---|---|---:|---|",
			"| 001 | 六角ボルト\\|M6<br>長さ  20 とワッシャー | 1,200 | 2026/12/30 |",
			"| A-2 |  | -5 |  |",
		].join("\n"));
	});
	it("Excel: 文字だけのデータがなくても、HTMLから変換できる", () => {
		expect(auto(clip("", EXCEL.html))).toContain("| 001 | 六角ボルト\\|M6<br>長さ  20 と ワッシャー | 1,200 | 2026/12/30 |");
	});
	it("Google スプレッドシート: セル内改行とリンクを保つ", () => {
		expect(auto(GOOGLE)).toBe("| 名前 | リンク |\n|---|---|\n| 1行目<br>2行目 | [資料 \\[v1\\]](https://example.com/a?b=1&c=2) |");
	});
	it("LibreOffice: 実際に出力したHTMLを変換できる（空白行・結合・特殊文字）", () => {
		const html = readFileSync("tests/fixtures/クリップボード_LibreOffice作成.html", "utf8");
		expect(auto(clip("", html))).toBe([
			"| 品番 | 名称 と 説明 | 数量 | 単価 | 日付 |",
			"|---|---|---:|---:|---|",
			"| 001 | ボルト\\|M6<br>(長さ 20) | 1,200 | ¥1,234.5 | 2026/12/30 |",
			"|  |  |  |  |  |",
			'| A-2 | 結合 |  |  | \\<b>&"引用" |',
		].join("\n"));
	});
	it("Numbers: 段落で囲まれたセルを変換できる", () => {
		const html = '<html><head><meta name="Generator" content="Cocoa HTML Writer"></head><body><table><tr><td><p class="p1"><b>見出し</b></p></td><td><p>値</p></td></tr><tr><td><p>一</p><p>二</p></td><td><p>3</p></td></tr></table></body></html>';
		expect(auto(clip("", html))).toBe("| 見出し | 値 |\n|---|---:|\n| 一<br>二 | 3 |");
	});
	it("HTMLがなくRTFなどが付く場合は、列のそろったTSVだけを変換する", () => {
		expect(auto(clip("a\tb\n1\t2\n"))).toBe("| a | b |\n|---:|---:|\n| 1 | 2 |");
		expect(auto(clip("a\tb\n1\t2\t3\n"))).toBeNull();
		expect(auto(clip("\tif x:\n\t\treturn"))).toBeNull();
	});
	it("1行だけの表は変換し、1列だけの表は自動では変換しない", () => {
		const row = excelHtml("<tr><td>a</td><td>b</td></tr>");
		const col = excelHtml("<tr><td>a</td></tr><tr><td>b</td></tr>");
		expect(auto(clip("a\tb\r\n", row))).toBe("| a | b |\n|---|---|");
		expect(auto(clip("a\r\nb\r\n", col))).toBeNull();
		expect(explicit(clip("a\r\nb\r\n", col))).toBe("| a |\n|---|\n| b |");
	});
	it("結合セルは左上だけに表示し、設定で範囲全体に表示できる。はみ出した文字は繰り返さない", () => {
		const html = excelHtml("<tr><td rowspan=2>縦</td><td colspan=2>横</td></tr><tr><td>1</td><td>2</td></tr><tr><td colspan=3 style='mso-ignore:colspan'>長い文字</td></tr>");
		expect(explicit(clip("縦\t横\t\r\n\t1\t2\r\n長い文字\t\t\r\n", html))).toBe("| 縦 | 横 |  |\n|---|---:|---:|\n|  | 1 | 2 |\n| 長い文字 |  |  |");
		expect(explicit(clip("", html), { mergedCells: "repeat" })).toBe("| 縦 | 横 | 横 |\n|---|---:|---:|\n| 縦 | 1 | 2 |\n| 長い文字 |  |  |");
	});
	it("文字のある非表示行は残す", () => {
		expect(explicit(clip("", excelHtml("<tr><td>a</td></tr><tr style='display:none'><td>b</td></tr>")))).toContain("| b |");
	});
});

describe("自動変換しない内容", () => {
	const table = "<table><tr><td>a</td><td>b</td></tr></table>";
	it.each([
		["通常の文章", clip("こんにちは。\n今日は良い天気です。")],
		["装飾付きの文章", clip("太字", "<b>太字</b>")],
		["URL", clip("https://example.com/a,b", '<a href="https://example.com/a,b">x</a>')],
		["画像", clip("", '<img src="x.png">')],
		["VS Codeのコード", clip("a\tb\nc\td", "<div style='white-space:pre'><div>a\tb</div><div>c\td</div></div>")],
		["CSV", clip("a,b\n1,2", "<span>a,b</span>")],
		["既存のMarkdown表", clip("| a | b |\n|---|---|\n| 1 | 2 |", table)],
		["表と文章が混ざったWebページ", clip("", `<p>説明</p>${table}`)],
		["表が複数あるWebページ", clip("", table + table)],
		["リンクのあるWebページの表", clip("", '<table><tr><td><a href="https://x.jp">a</a></td><td>b</td></tr></table>')],
		["空白だけの表", clip("", "<table><tr><td></td><td></td></tr></table>")],
		["1つのセル", clip("a", excelHtml("<tr><td>a</td></tr>"))],
	])("%s", (_, c) => expect(auto(c)).toBeNull());
	it("Ctrl+Shift+V やエディタからのコピー（文字だけ）は、TSVでも変換しない", () => expect(auto(clip("a\tb\n1\t2"), true)).toBeNull());
	it("表計算ソフトの名前を文章に含むWebページを、表計算ソフトと誤認しない", () => {
		expect(auto(clip("", "<table><tr><td>urn:schemas-microsoft-com:office:excel</td><td><b>x</b></td></tr></table>"))).toBeNull();
	});
});

describe("「Markdown表として貼り付け」", () => {
	it("CSV・TSV・1列の文字を変換する", () => {
		expect(explicit(clip('a,b\n"x,1","改行\nあり"'))).toBe("| a | b |\n|---|---|\n| x,1 | 改行<br>あり |");
		expect(explicit(clip("a\tb\n1\t2"))).toBe("| a | b |\n|---:|---:|\n| 1 | 2 |");
		expect(explicit(clip("東京\n大阪, 京都"))).toBe("| 東京 |\n|---|\n| 大阪, 京都 |");
	});
	it("区切りのない1行の文字は表にしない", () => {
		expect(readTables(clip("https://example.com"), "topleft")).toEqual([]);
		expect(readTables(clip("  \n "), "topleft")).toEqual([]);
	});
	it("列数の異なる行は、空白セルを補う", () => expect(explicit(clip("a\tb\tc\n1\n1\t2\n"))).toBe("| a | b | c |\n|---:|---:|---|\n| 1 |  |  |\n| 1 | 2 |  |"));
	it("複数の表は空行で区切る", () => expect(explicit(clip("", "<table><tr><td>a</td></tr></table><p>x</p><table><tr><td>b</td></tr></table>"))).toBe("| a |\n|---|\n\n| b |\n|---|"));
	it("見出しなし、改行の置換、空白行・空白列の削除、列幅の整形", () => {
		const c = clip('名前\t\t数\n"あ\nい"\t\t10\n\t\t\n');
		expect(explicit(c, { header: false })).toBe("|  |  |  |\n|---|---|---|\n| 名前 |  | 数 |\n| あ<br>い |  | 10 |\n|  |  |  |");
		expect(explicit(c, { keepLineBreaks: false, keepEmptyCells: false, keepEmptyRows: false, alignColumns: true })).toBe("| 名前  |  数 |\n|-------|----:|\n| あ い |  10 |");
	});
	it("^l ^c ^r の列配置（Excel to Markdown Table 互換）", () => expect(explicit(clip("^c名前\t^R数\t^l他\nx\ty\t1"))).toBe("| 名前 | 数 | 他 |\n|:---:|---:|:---|\n| x | y | 1 |"));
	it("5万セルを5秒以内に変換する", () => {
		const rows = Array.from({ length: 5000 }, (_, i) => Array.from({ length: 10 }, (_, j) => `値${i}-${j}`));
		const html = excelHtml(rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join(""));
		const text = rows.map((r) => r.join("\t")).join("\r\n") + "\r\n";
		const start = performance.now();
		expect(auto(clip(text, html))!.split("\n")).toHaveLength(5001);
		expect(performance.now() - start).toBeLessThan(5000);
	});
});

describe("TSVとCSV", () => {
	it("引用符で囲まれたセルと、文字としての引用符を区別する", () => {
		expect(parseTsv('"a\tb"\t"c""d"\t"そのまま"\t5" 管\n"閉じない\tx')).toEqual([["a\tb", 'c"d', '"そのまま"', '5" 管'], ['"閉じない', "x"]]);
		expect(parseCsv('"a";"b;c"\n1;2')).toEqual([["a", "b;c"], ["1", "2"]]);
	});
	it("書き出したTSVを読み戻せる", () => {
		const rows = [["a\nb", '"q"', "x\ty"], ['"', "", 'p"q']];
		expect(parseTsv(toTsv(rows))).toEqual(rows);
	});
	it("全角文字の幅", () => expect(displayWidth("aあｱ🙂")).toBe(6));
});

describe("エディタへの挿入", () => {
	const T = ["| a |", "|---|"];
	it.each([
		["空のノート", "‸", "| a |\n|---|\n‸"],
		["文章の途中", "前‸後", "前\n\n| a |\n|---|\n\n‸後"],
		["文章のすぐ下", "前\n‸\n後", "前\n\n| a |\n|---|\n‸\n後"],
		["前後が空行", "前\n\n‸\n\n後", "前\n\n| a |\n|---|\n‸\n後"],
		["選択範囲の置き換え", "前\n\n«古い\n文»\n\n後", "前\n\n| a |\n|---|\n‸\n後"],
		["字下げされた空行", "    ‸", "| a |\n|---|\n‸"],
		["コールアウトの中", "> [!note] 題\n> ‸", "> [!note] 題\n> \n> | a |\n> |---|\n> ‸"],
		["表全体の置き換え", "«| x |\n|---|»", "| a |\n|---|\n‸"],
	])("%s", (_, before, after) => {
		const { ed, cm } = editor(before);
		const original = cm.getValue();
		expect(insertPlace(ed)).toBe("ok");
		insertTable(ed, T);
		expect(cm.marked()).toBe(after);
		cm.undo();
		expect(cm.getValue()).toBe(original);
		expect(cm.undo()).toBe(false);
	});
	it.each([
		["表の中", "| a | b |\n|---|---|\n| 1‸ | 2 |", "table"],
		["表の一部の選択", "前\n\n«前\n\n| a |\n|---|»\n| 1 |", "table"],
		["プロパティ", "---\na: ‸\n---\n", "literal"],
		["コードブロック", "```\n‸\n```", "literal"],
		["リスト内のコードブロック", "- ```js\n  ‸\n  ```", "literal"],
		["コールアウト内のコードブロック", "> ```\n> ‸\n> ```", "literal"],
		["字下げのコード", "文\n\n    console.log(1)‸", "literal"],
		["タブで字下げしたコード", "\tcode‸", "literal"],
		["字下げのコードの間の空行", "    a\n‸\n    b", "literal"],
		["見出しの直後の字下げのコード", "# 題\n    code‸", "literal"],
		["コールアウト内の字下げのコード", "> 文\n>\n>     code‸", "literal"],
		["リスト内の字下げのコード", "- 項目\n\n      code‸", "literal"],
		["リストの後の段落に続く字下げのコード", "- 項目\n\n文\n\n    code‸", "literal"],
		["リスト内の段落", "1. 項目\n\n    文‸", "ok"],
		["入れ子のリスト", "- a\n    - b\n        - c‸", "ok"],
		["段落の続きの字下げ", "文\n    続き‸", "ok"],
		["字下げのコードの後の空行", "    code\n‸", "ok"],
		["数式ブロック", "$$\n‸\n$$", "literal"],
		["コードブロックの後", "```\nx\n```\n‸", "ok"],
		["表の直前", "‸| a |\n|---|", "ok"],
	])("挿入できる場所の判定: %s", (_, text, place) => expect(insertPlace(editor(text).ed)).toBe(place));
});

describe("Markdownの表の検出", () => {
	it("見出しと区切り行の列数が一致する表だけを検出する", () => {
		expect(tableAt(["文", "| a | b |", "|---|---|", "| 1 | 2 |", "# 見出し"], 3)).toEqual({ from: 1, to: 3 });
		expect(tableAt(["| a | b |", "|---|"], 0)).toBeNull();
		expect(tableAt(["a | b", "--- | :-:", "c | d"], 2)).toEqual({ from: 0, to: 2 });
		expect(tableAt(["文", "| a |", "|---|"], 0)).toBeNull();
		expect(hasMarkdownTable("a|b\nc|d")).toBe(false);
	});
	it("文中の ``` や $$ をブロックと誤認しない", () => {
		expect(isLiteralBlock(["```x``` です", "$$a$$", "x"], 2)).toBe(false);
	});
});

describe("Excel用の表としてコピー", () => {
	const DOC = "# 題\n\n| 品番 | 説明 |\n|:--|--:|\n| 001 | a\\|b<br>**太字** |\n| x |  |\n\n後";
	const all = [["品番", "説明"], ["001", "a\\|b<br>**太字**"], ["x", ""]];
	it("カーソル位置の表を、区切り行を除いて取り出す", () => {
		expect(selectedTables(editor(DOC.replace("品番", "品‸番")).ed)).toEqual([all]);
		expect(selectedTables(editor(DOC.replace("001", "0‸01")).ed)).toEqual([all]);
		expect(selectedTables(editor("‸" + DOC).ed)).toEqual([]);
	});
	it("複数行を選ぶと選んだ行だけ、セルの一部を選ぶと表全体を対象にする", () => {
		expect(selectedTables(editor("| a |\n|---|\n«| 1 |\n| 2 |»\n| 3 |").ed)).toEqual([[["1"], ["2"]]]);
		expect(selectedTables(editor("| a |\n|---|\n| «1» |\n| 2 |").ed)).toEqual([[["a"], ["1"], ["2"]]]);
		expect(selectedTables(editor("«| a |\n|---|\n\n文\n\n| b |\n|---|\n»| 1 |").ed)).toEqual([[["a"]], [["b"]]]);
	});
	it("コールアウトとリストの中の表も対象にし、コードブロックは除く", () => {
		expect(selectedTables(editor("> [!n]\n>\n> | a |\n> |---|\n> | ‸1 |").ed)).toEqual([[["a"], ["1"]]]);
		expect(selectedTables(editor("- x\n\n  | a |\n  |---|\n  | ‸1 |").ed)).toEqual([[["a"], ["1"]]]);
		expect(selectedTables(editor("```\n| a |\n|---|\n| ‸1 |\n```").ed)).toEqual([]);
		expect(selectedTables(editor("文\n\n    | a |\n    |---|\n    | ‸1 |").ed)).toEqual([]);
		expect(selectedTables(editor("1. x\n\n    | a |\n    |---|\n    | ‸1 |").ed)).toEqual([[["a"], ["1"]]]);
	});
	it("エスケープ・改行・装飾・リンク・Power Tables形式を、表示される文字に戻す", () => {
		expect(tablesToClipboard([all], true).text).toBe('品番\t説明\r\n001\t"a|b\n太字"\r\nx\t');
		expect(plainCell("[資料](https://example.com)")).toEqual({ text: "資料", url: "https://example.com" });
		expect(plainCell("[x](javascript:alert)")).toEqual({ text: "x" });
		expect(plainCell("[[ノート\\|別名]]").text).toBe("別名");
		expect(plainCell("![[図.png\\|100]]").text).toBe("図.png");
		expect(plainCell('<span class="ptb" data-f="=SUM(A1:A2)" style="background:#FFF">3</span>').text).toBe("3");
	});
	it("空の見出し行を除き、表の間に空白行を入れ、列数をそろえる", () => {
		expect(tablesToClipboard([[["", ""], ["a", "b"]], [["c"]]], true).text).toBe("a\tb\r\n\t\r\nc\t");
	});
	it.each(["=1+1", "=cmd|' /C calc'!A0", "+SUM(1)", "-A1", "@SUM(1)", "＝1+1", "+81-3-1234", "- 項目"])("数式になりうる文字を保護する: %s", (s) => {
		expect(isFormulaLike(s)).toBe(true);
		const { text, html } = tablesToClipboard([[[s]]], true);
		expect(text).toBe("'" + s);
		const td = new DOMParser().parseFromString(html, "text/html").querySelector("td")!;
		expect(td.textContent).toBe("'" + s);
		expect(td.getAttribute("style")).toBe("mso-number-format:'\\@'");
		expect(JSON.parse(td.getAttribute("data-sheets-value")!)).toEqual({ 1: 2, 2: s });
	});
	it.each(["-5", "-1,234.5", "+5", "-12%", "-", "---", "a=b", "2026-12-30"])("数式ではない文字は変えない: %s", (s) => {
		expect(tablesToClipboard([[[s]]], true).text).toBe(s);
	});
	it("Excelが数値や日付に変える文字は、HTMLで文字列に指定する", () => {
		const styled = (s: string): boolean => tablesToClipboard([[[s]]], true).html.includes("mso-number-format");
		expect(["001", "1-2", "12345678901234567", "A1"].map(styled)).toEqual([true, true, true, true]);
		expect(["100", "2026-12-30", "名前"].map(styled)).toEqual([false, false, false]);
	});
	it("安全なコピーを無効にすると、そのまま出力する", () => {
		const { text, html } = tablesToClipboard([[["=1+1", "\\<b>&"]]], false);
		expect(text).toBe("=1+1\t<b>&");
		expect(html).toContain("<td>=1+1</td><td>&lt;b&gt;&amp;</td>");
	});
	it("Excelから貼り付けた表を、同じTSVに戻せる", () => {
		const grid = detectTable(EXCEL, false, "topleft")!;
		const { ed } = editor("‸");
		insertTable(ed, gridToMarkdown(grid, OPTIONS));
		(ed as unknown as CmEditor).setCursor({ line: 0, ch: 3 });
		expect(parseTsv(tablesToClipboard(selectedTables(ed), true).text)).toEqual(parseTsv(EXCEL.text));
	});
});

describe("貼り付けイベントと設定", () => {
	type Handler = (...args: unknown[]) => void;
	function setup(over: Partial<PluginSettings["clipboard"]> = {}, plugins: string[] = []): { paste(ed: Editor, c: ClipboardContent, o?: { handled?: boolean; types?: string[]; target?: Element }): boolean; menu(ed: Editor): string[]; commands: { id: string; editorCheckCallback(c: boolean, e: Editor): boolean }[] } {
		const handlers = new Map<string, Handler>();
		const commands: never[] = [];
		const settings = mergeSettings({ clipboard: { ...DEFAULT_CLIPBOARD, ...over } });
		const host = {
			settings, registerEvent() {}, addCommand: (c: never) => commands.push(c),
			app: { plugins: { enabledPlugins: new Set(plugins) }, workspace: { on: (n: string, fn: Handler) => handlers.set(n, fn) } },
		};
		new ClipboardFeature(host as never).register();
		return {
			commands,
			paste(ed, c, { handled = false, types = ["text/plain", "text/html"], target = document.body } = {}) {
				let prevented = handled;
				const evt = { defaultPrevented: handled, target, preventDefault: () => (prevented = true), clipboardData: { types, getData: (t: string) => (t === "text/html" ? c.html : c.text) } };
				handlers.get("editor-paste")!(evt, ed, null);
				return prevented;
			},
			menu(ed) {
				const titles: string[] = [];
				const item = { setSection: () => item, setIcon: () => item, onClick: () => item, setTitle: (t: string) => (titles.push(t), item) };
				handlers.get("editor-menu")!({ addItem: (fn: (i: unknown) => void) => fn(item) }, ed, null);
				return titles;
			},
		};
	}

	it("表を変換し、1回の「元に戻す」で戻せる", () => {
		const { ed, cm } = editor("前‸");
		cm.replaceRange("x", { line: 0, ch: 1 }, undefined, "input.type");
		expect(setup().paste(ed, EXCEL)).toBe(true);
		expect(cm.getValue()).toContain("| 001 |");
		cm.undo();
		expect(cm.getValue()).toBe("前x");
	});
	it.each([
		["自動変換が無効", setup.bind(null, { autoPaste: false }), {}],
		["機能全体が無効", setup.bind(null, { enabled: false }), {}],
		["統合元のプラグインが有効", setup.bind(null, {}, ["obsidian-excel-to-markdown-table"]), {}],
		["文字だけの貼り付け", setup, { types: ["text/plain"] }],
	])("標準の貼り付けに任せる: %s", (_, make, o) => {
		const { ed, cm } = editor("前‸");
		expect(make().paste(ed, EXCEL, o)).toBe(false);
		expect(cm.getValue()).toBe("前");
	});
	it("ほかのプラグインが処理した貼り付け、表のセル内、コードブロックの中、複数カーソルでは何もしない", () => {
		const { ed, cm } = editor("‸");
		setup().paste(ed, EXCEL, { handled: true });
		const widget = document.createElement("div");
		widget.className = "cm-table-widget";
		setup().paste(ed, EXCEL, { target: widget.appendChild(document.createElement("div")) });
		expect(cm.getValue()).toBe("");
		expect(setup().paste(editor("```\n‸\n```").ed, EXCEL)).toBe(false);
		const multi = { ...editor("‸").ed, listSelections: () => [1, 2] } as never;
		expect(setup().paste(multi, EXCEL)).toBe(false);
	});
	it("右クリックメニューは、設定と表の有無に合わせる", () => {
		expect(setup().menu(editor("| a‸ |\n|---|").ed)).toEqual(["Markdown表として貼り付け", "Excel用の表としてコピー"]);
		expect(setup().menu(editor("文‸").ed)).toEqual(["Markdown表として貼り付け"]);
		expect(setup({ menu: false }).menu(editor("‸").ed)).toEqual([]);
	});
	it("コマンドは機能が無効のときだけ使えない", () => {
		expect(setup().commands.map((c) => c.id)).toEqual(["paste-as-markdown-table", "copy-table-for-excel"]);
		expect(setup({ enabled: false }).commands.some((c) => c.editorCheckCallback(true, editor("‸").ed))).toBe(false);
	});
	it("以前の版の設定に、クリップボード変換の初期値を補う", () => {
		const s = mergeSettings({ outputFolder: "x" });
		expect(s.outputFolder).toBe("x");
		expect(s.clipboard).toEqual({ enabled: true, autoPaste: true, header: true, keepLineBreaks: true, keepEmptyCells: true, keepEmptyRows: true, alignColumns: false, menu: true, notify: false, safeCopy: true });
	});
});
