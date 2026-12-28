import { addr } from "./a1";
import { type Block, type TableBlock, computeBlocks } from "./blocks";
import { toPowerTables } from "./formula";
import { type PtbCell, buildPtb, encodeUrl, escapeCell, escapeChars, escapeInline, escapeParagraph } from "./inline";
import type { BlockMeta, Metadata, SheetMeta } from "./metadata";
import type { Cell, ConversionStats, ExcelToMdOptions, Issue, SheetModel, StyleJson, WorkbookModel } from "./types";
import { META_TOKEN, imageToken } from "./tokens";
import { hash } from "./values";

export interface MarkdownFile {
	/** ファイル名に付けるシート名（1ファイルにまとめる場合は null） */
	sheet: string | null;
	/** 元のブックでの並び順の番号（01から）。シートが100枚以上なら桁を増やす */
	number: string;
	text: string;
}

export interface ToMarkdownResult {
	files: MarkdownFile[];
	meta: Metadata;
	stats: ConversionStats;
	issues: Issue[];
	/** 実際に使用した画像の番号と、ファイル名に使うシート名 */
	usedImages: { image: number; sheet: string; seq: number }[];
	headings: string[];
}

const NUMERIC = /^-?[\d,]*\.?\d+%?$/;

export function toMarkdown(model: WorkbookModel, title: string, source: Metadata["source"], opts: ExcelToMdOptions, now: string): ToMarkdownResult {
	const issues: Issue[] = [];
	const stats: ConversionStats = { sheets: 0, tables: 0, rows: 0, cols: 0, images: 0, formulas: 0 };
	const used = new Map<number, { image: number; sheet: string; seq: number }>();
	const metas: SheetMeta[] = [];
	const bodies: { sheet: SheetModel; lines: string[] }[] = [];

	for (const sheet of model.sheets) {
		const selected = !opts.sheets || opts.sheets.includes(sheet.name);
		if (!selected) {
			issues.push({ level: "critical", message: `シート「${sheet.name}」は選択していないため、Markdownにも補助メタデータにも含まれません。` });
			continue;
		}
		if (sheet.state !== "visible" && !opts.includeHiddenSheets) {
			metas.push({ model: sheet, emitted: false, blocks: [] });
			issues.push({ level: opts.saveMeta ? "info" : "critical", message: `非表示シート「${sheet.name}」は本文に出力していません${opts.saveMeta ? "（補助メタデータに保存し、Excelへ戻すときに復元します）" : ""}。` });
			continue;
		}
		if (sheet.state !== "visible") issues.push({ level: "info", message: `シート「${sheet.name}」は元のExcelで非表示です。` });
		const { lines, blocks } = sheetToMarkdown(sheet, model, opts, stats, used, issues);
		stats.sheets++;
		bodies.push({ sheet, lines });
		metas.push({ model: sheet, emitted: true, blocks });
	}
	if (!bodies.length) throw new Error("変換できるシートがありません。");

	if (opts.saveMeta && !opts.addProperties) issues.push({ level: "critical", message: "変換元の情報をプロパティに追加しないため、Excelへ戻すときに補助メタデータを見つけられず、数式・書式などを復元できません。" });

	const front = opts.addProperties ? ["---", `excel-source: ${JSON.stringify(`${source.name}.${source.ext}`)}`, ...(opts.saveMeta ? [`excel-meta: "[[${META_TOKEN}]]"`] : []), "---", ""] : [];
	const head = `# ${escapeInline(title)}`;
	const files: MarkdownFile[] =
		opts.layout === "single"
			? [{ sheet: null, number: "", text: [...front, head, ...bodies.flatMap((b) => ["", ...b.lines])].join("\n") + "\n" }]
			: bodies.map((b) => ({ sheet: b.sheet.name, number: String(model.sheets.indexOf(b.sheet) + 1).padStart(Math.max(2, String(model.sheets.length).length), "0"), text: [...front, head, "", ...b.lines].join("\n") + "\n" }));

	const meta: Metadata = {
		created: now,
		source,
		options: { layout: opts.layout, mode: opts.mode, embedColors: opts.embedColors, dateStyle: opts.dateStyle, mergedCells: opts.mergedCells, keepComments: opts.keepComments, extractImages: opts.extractImages },
		styles: model.styles,
		images: model.images.map((m, i) => ({ ext: m.ext, file: used.has(i) ? imageToken(i, m.ext) : "" })),
		names: model.names,
		...(model.theme ? { theme: model.theme } : {}),
		sheets: metas,
	};
	return { files, meta, stats, issues, usedImages: [...used.values()], headings: bodies.map((b) => b.sheet.name) };
}

function sheetToMarkdown(
	sheet: SheetModel,
	model: WorkbookModel,
	opts: ExcelToMdOptions,
	stats: ConversionStats,
	used: Map<number, { image: number; sheet: string; seq: number }>,
	issues: Issue[]
): { lines: string[]; blocks: BlockMeta[] } {
	const lines = [`## ${escapeCell(sheet.name)}`, ""];
	const blocks: BlockMeta[] = [];
	const where = `シート「${sheet.name}」`;
	for (const cells of sheet.rows.values()) {
		for (const cell of cells.values()) {
			if (!cell.f) continue;
			stats.formulas++;
			if (!opts.keepFormulas) delete cell.f;
		}
	}
	const list: Block[] = computeBlocks(sheet, opts);
	for (const b of list) {
		if (b.kind === "text") {
			const cell = sheet.rows.get(b.row)!.get(b.col)!;
			const text = escapeParagraph(cellText(cell, opts));
			lines.push(cell.link ? linkMarkup(text, cell.link) : text, "");
			blocks.push({ kind: "text", row: b.row, col: b.col, h: hash(normalize(cellText(cell, opts))) });
			continue;
		}
		const t = tableToMarkdown(sheet, b, model.styles, opts);
		lines.push(...t.lines, "");
		blocks.push(t.meta);
		stats.tables++;
		stats.rows += b.rows.length;
		stats.cols = Math.max(stats.cols, b.cols.length);
	}
	if (!list.length) lines.push("%%空白のシート%%", "");

	if (opts.extractImages) {
		let seq = 0;
		for (const p of [...sheet.images].sort((a, b) => a.from.row - b.from.row || a.from.col - b.from.col)) {
			seq++;
			if (!used.has(p.image)) used.set(p.image, { image: p.image, sheet: sheet.name, seq });
			lines.push(`![[${imageToken(p.image, model.images[p.image].ext)}]]`, "");
			stats.images++;
		}
	} else if (sheet.images.length) issues.push({ level: "critical", message: `${where}の画像 ${sheet.images.length} 件は、設定により抽出していません。` });

	const callout = (kind: string, title: string, items: string[]): void => {
		lines.push(`> [!excel-${kind}] ${title}`, ...items.map((i) => `> - ${i}`), "");
	};
	const notes: string[] = [];
	let hiddenNotes = 0;
	for (const [r, cells] of sheet.rows) {
		for (const [c, cell] of cells) {
			if (!cell.note) continue;
			if (!opts.keepComments) {
				hiddenNotes++;
				delete cell.note;
			} else notes.push(`**${addr(r, c)}**: ${escapeCell(cell.note)}`);
		}
	}
	if (hiddenNotes) issues.push({ level: "warn", message: `${where}のコメント・メモ ${hiddenNotes} 件は、設定により出力していません。` });
	if (notes.length) callout("comment", "セルのコメント", notes);
	if (sheet.charts.length) {
		callout("chart", "グラフ（元データの参照情報）", sheet.charts.map((g) => {
			const series = g.series.map((s) => `${escapeCell(s.name || "系列")}（${escapeCell(s.ref || "参照なし")}）`).join("、");
			return `**${g.cell}** ${g.type}${g.title ? `「${escapeCell(g.title)}」` : ""}${series ? `: ${series}` : ""}`;
		}));
		issues.push({ level: "critical", message: `${where}のグラフ ${sheet.charts.length} 件は、種類・タイトル・参照範囲のみを記録しました。グラフ自体は復元できません。` });
	}
	if (sheet.shapes.length) {
		callout("shape", "図形・テキストボックス", sheet.shapes.map((g) => `**${g.cell}** ${escapeCell(g.name)}${g.text ? `: ${escapeCell(g.text)}` : ""}`));
		issues.push({ level: "critical", message: `${where}の図形 ${sheet.shapes.length} 件は、位置と文字のみを記録しました。図形自体は復元できません。` });
	}
	if (!opts.saveMeta) {
		if (sheet.merges.length) issues.push({ level: "warn", message: `${where}のセル結合 ${sheet.merges.length} 件は、補助メタデータを保存しないため失われます。` });
		if (sheet.extras.conditional?.length || sheet.extras.validations) issues.push({ level: "warn", message: `${where}の条件付き書式・入力規則は、補助メタデータを保存しないため失われます。` });
	}
	if (!opts.includeHiddenCells && ([...sheet.rowDims.values()].some((d) => d.hidden) || [...sheet.colDims.values()].some((d) => d.hidden))) {
		issues.push({ level: opts.saveMeta ? "info" : "critical", message: `${where}の非表示の行・列は本文に出力していません。` });
	}
	while (lines[lines.length - 1] === "") lines.pop();
	return { lines, blocks };
}

export function normalize(s: string): string {
	return s.replace(/\r\n?/g, "\n").replace(/^[ \t]+|[ \t]+$/g, "");
}

/** セルの表示文字列。数式の結果を保持しない設定では数式そのものを表示する。 */
export function cellText(cell: Cell, opts: Pick<ExcelToMdOptions, "keepResults">): string {
	return cell.f && (!opts.keepResults || cell.v === null) ? "=" + cell.f : cell.text;
}

/** Markdownに出力するリンク先。ブック内リンクは見出しへのリンクにする。 */
export function linkUrl(link: string): string {
	const internal = /^#?(?:'((?:[^']|'')+)'|([^!']+))!\$?[A-Za-z]+\$?\d+/.exec(link);
	return internal && !/^[a-z]+:/i.test(link) ? "#" + encodeUrl((internal[1] ?? internal[2]).replace(/''/g, "'")) : encodeUrl(link);
}

function linkMarkup(text: string, link: string): string {
	return `[${text.replace(/\]/g, "\\]") || escapeCell(link)}](${linkUrl(link)})`;
}

function argbHex(c: { argb?: string } | undefined): string | null {
	return c?.argb && /^[0-9A-F]{8}$/i.test(c.argb) ? "#" + c.argb.slice(2).toUpperCase() : null;
}

/** Power Tables形式で埋め込む背景色・文字色。白背景・黒文字は省略する。 */
export function cellColors(style: StyleJson | undefined): { bg: string | null; fg: string | null } {
	const fill = style?.fill;
	const bg = fill?.type === "pattern" && fill.pattern !== "none" ? argbHex(fill.pattern === "solid" ? fill.fgColor : (fill.fgColor ?? fill.bgColor)) : null;
	const fg = argbHex(style?.font?.color);
	const back = bg === "#FFFFFF" ? null : bg;
	const dark = back ? luminance(back) < 0.45 : false;
	// 背景色だけではダークテーマで読めなくなるため、明るい背景には黒文字を明示する
	return { bg: back, fg: fg && fg !== "#000000" ? fg : back && !dark ? "#000000" : null };
}

function luminance(hex: string): number {
	const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
	return 0.299 * r + 0.587 * g + 0.114 * b;
}

/** Power Tablesの表示形式タグ。数式が再計算されても桁区切りなどが変わらないようにする。 */
function ptFormat(fmt: string | undefined): string | null | undefined {
	if (!fmt || fmt === "General") return null;
	let m = /^(#,##)?0(?:\.(0{1,6}))?(?:_ |_\))?$/.exec(fmt);
	if (m) return `n:${m[2]?.length ?? 0}:${m[1] ? 1 : 0}:minus`;
	m = /^(?:"([¥￥$€£])"|\\?([¥￥$€£])|\[\$([¥￥$€£])-\w+\])#,##0(?:\.(0{1,6}))?$/.exec(fmt);
	if (m) return `c:${m[1] ?? m[2] ?? m[3]}:${m[4]?.length ?? 0}:minus`;
	m = /^0(?:\.(0{1,6}))?%$/.exec(fmt);
	return m ? `p:${m[1]?.length ?? 0}` : undefined;
}

function mergeFonts(cell: Cell, style: StyleJson | undefined, text: string, header: boolean): string {
	const wrap = (s: string, f: StyleJson["font"] | undefined, atEdge: boolean): string => {
		const m = /^(\s*)([\s\S]*?)(\s*)$/.exec(s)!;
		let core = m[2];
		if (!core) return s;
		// 前後が文字に接していて記号で始まる・終わる強調は、CommonMarkでは強調にならない
		if (!atEdge && !(/^[\p{L}\p{N}]/u.test(core) && /[\p{L}\p{N}]$/u.test(core))) return s;
		if (f?.strike) core = `~~${core}~~`;
		if (f?.italic) core = `*${core}*`;
		if (f?.bold && !header) core = `**${core}**`;
		if (f?.underline && f.underline !== "none") core = `<u>${core}</u>`;
		return m[1] + core + m[3];
	};
	if (cell.runs && cell.runs.length > 1) {
		const parts = cell.runs.map((r) => ({ text: r.text.replace(/\r\n?/g, "\n"), font: r.font }));
		const chars = escapeChars(parts.map((r) => r.text).join(""));
		let at = 0;
		return parts.map((r) => wrap(chars.slice(at, (at += r.text.length)).join(""), r.font, false)).join("");
	}
	return wrap(text, cell.link ? { ...style?.font, underline: false } : (cell.runs?.[0]?.font ?? style?.font), true);
}

function tableToMarkdown(sheet: SheetModel, b: TableBlock, styles: StyleJson[], opts: ExcelToMdOptions): { lines: string[]; meta: BlockMeta & { kind: "table" } } {
	const meta: BlockMeta & { kind: "table" } = { kind: "table", rows: b.rows, cols: b.cols, h: [], pf: {} };
	const master = new Map<string, Cell>();
	if (opts.mergedCells === "repeat") {
		const lastR = b.rows[b.rows.length - 1];
		const lastC = b.cols[b.cols.length - 1];
		for (const [r1, c1, r2, c2] of sheet.merges) {
			const top = sheet.rows.get(r1)?.get(c1);
			if (!top || top.v === null) continue;
			for (let r = r1; r <= Math.min(r2, lastR); r++) for (let c = c1; c <= Math.min(c2, lastC); c++) if (r !== r1 || c !== c1) master.set(addr(r, c), { t: top.t, v: top.v, text: top.text, ...(top.s !== undefined ? { s: top.s } : {}) });
		}
	}
	const at = (r: number, c: number): Cell | undefined => master.get(addr(r, c)) ?? sheet.rows.get(r)?.get(c);
	const coords = {
		sheet: sheet.name,
		row: new Map(b.rows.map((r, i) => [r, i + 1])),
		col: new Map(b.cols.map((c, i) => [c, i + 1])),
		readable: (r: number, c: number): boolean => {
			const x = at(r, c);
			if (!x || x.v === null) return !x?.f;
			if (x.t === "s") return !/[<>*_~`$\\|=]/.test(x.text) && !NUMERIC.test(x.text.trim());
			if (x.t !== "n") return false;
			const shown = x.text.trim();
			if (!NUMERIC.test(shown) && !/^-?[¥￥$€£][\d,]+(\.\d+)?$/.test(shown)) return false;
			const n = Number(shown.replace(/[,%¥￥$€£]/g, "")) / (shown.endsWith("%") ? 100 : 1);
			return Math.abs(n - Number(x.v)) <= Math.abs(Number(x.v)) * 1e-12;
		},
		hasValue: (r: number, c: number): boolean => {
			const x = sheet.rows.get(r)?.get(c);
			return !!x && (x.v !== null || !!x.f);
		},
	};
	const embed = opts.mode === "preserve";
	const rows = b.rows.map((r, i) => {
		const hashes: string[] = [];
		const cells = b.cols.map((c) => {
			const cell = at(r, c);
			if (!cell) {
				hashes.push(hash(""));
				return "";
			}
			const style = cell.s === undefined ? undefined : styles[cell.s];
			const shown = cellText(cell, opts);
			hashes.push(hash(normalize(shown)));
			let inner = escapeCell(normalize(shown));
			if (embed) inner = mergeFonts(cell, style, inner, i === 0);
			if (cell.link) inner = linkMarkup(inner, cell.link);
			if (!embed) return inner;
			const p: PtbCell = { bg: null, fg: null, formula: null, fmt: null, inner };
			// 見出し行はMarkdownの表として既に強調されるため、色は補助メタデータだけに残す
			if (opts.embedColors && i > 0) Object.assign(p, cellColors(style));
			// 数値の結果だけを対象とし、Power Tablesの丸め（小数4桁）で値が変わる数式は埋め込まない
			if (cell.f && !cell.arr && cell.t === "n" && opts.keepResults) {
				const fmt = ptFormat(style?.numFmt);
				const v = Number(cell.v);
				const exact = fmt === null ? Math.round(v * 10000) / 10000 === v && Math.abs(v) < 1e15 : fmt !== undefined;
				const f = exact ? toPowerTables(cell.f, coords, [r, c]) : null;
				if (f) {
					p.formula = f;
					p.fmt = fmt ?? null;
					meta.pf[`${r},${c}`] = f;
				}
			}
			return buildPtb(p);
		});
		meta.h.push(hashes);
		return cells;
	});
	const align = b.cols.map((c) => {
		let num = 0;
		let filled = 0;
		for (const r of b.rows.slice(1)) {
			const x = at(r, c);
			if (!x || x.v === null) continue;
			filled++;
			if (x.t === "n") num++;
		}
		return filled > 0 && num * 2 > filled ? "---:" : "---";
	});
	const line = (cells: string[]): string => `| ${cells.join(" | ")} |`;
	return { lines: [line(rows[0]), `|${align.join("|")}|`, ...rows.slice(1).map(line)], meta };
}
