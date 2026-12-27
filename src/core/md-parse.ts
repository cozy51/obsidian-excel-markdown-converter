import { fromMarkdown } from "mdast-util-from-markdown";
import { gfmTableFromMarkdown } from "mdast-util-gfm-table";
import { gfmTable } from "micromark-extension-gfm-table";
import { parseInline } from "./inline";

export interface MdTable {
	kind: "table";
	/** 文書内での出現順 */
	index: number;
	/** エスケープを解除する前のセル文字列。先頭行が見出し行 */
	rows: string[][];
	align: ("left" | "right" | "center" | null)[];
	/** 直前の見出し */
	heading: string;
}
export interface MdText {
	kind: "text";
	/** 元のMarkdown */
	raw: string;
	/** Excelに出力する行 */
	lines: { text: string; heading: number }[];
	/** 改行を保った全文（元のセルとの照合用） */
	full: string;
	images: string[];
	wiki: number;
	code: boolean;
}
export type MdBlock = MdTable | MdText;

export interface MdSection {
	/** 見出し。最初の見出しより前の本文は null */
	name: string | null;
	blocks: MdBlock[];
}

export interface MdDoc {
	frontmatter: string | null;
	title: string | null;
	sections: MdSection[];
	tables: MdTable[];
	metaLink: string | null;
}

export function splitFrontmatter(src: string): { frontmatter: string | null; body: string } {
	const m = /^---[ \t]*\r?\n([\s\S]*?)(?:\r?\n)?---[ \t]*(?:\r?\n|$)/.exec(src);
	return m ? { frontmatter: m[1], body: src.slice(m[0].length) } : { frontmatter: null, body: src };
}

/** 表の1行を、GFMの規則（\| は区切りではない）に従ってセルへ分割する。 */
export function splitRow(line: string): string[] {
	const cells: string[] = [];
	let cur = "";
	for (let i = 0; i < line.length; i++) {
		if (line[i] === "\\" && i + 1 < line.length) {
			cur += line[i] + line[++i];
		} else if (line[i] === "|") {
			cells.push(cur);
			cur = "";
		} else cur += line[i];
	}
	cells.push(cur);
	if (cells[0].trim() === "") cells.shift();
	if (cells.length > 1 && cells[cells.length - 1].trim() === "") cells.pop();
	return cells.map((c) => c.replace(/^[ \t]+|[ \t]+$/g, ""));
}

/**
 * 構文解析器に渡す文書を短くする。| で始まる行が続く範囲では、先頭の数行だけで表かコードかなどの
 * 種類が決まり、以降の行が別のブロックを始めることはないため、残りを省いても構造は変わらない。
 */
function condense(body: string): { text: string; lineOf: number[] } {
	const out: string[] = [];
	const lineOf: number[] = [];
	let run = 0;
	body.split("\n").forEach((l, i) => {
		run = l.startsWith("|") ? run + 1 : 0;
		if (run > 5) return;
		out.push(l);
		lineOf.push(i);
	});
	return { text: out.join("\n"), lineOf };
}

const plain = (s: string): string => parseInline(s).text.replace(/\n/g, " ").trim();

/** CommonMark/GFMの構文木から、見出し・表・本文を取り出す（コードブロック内の表などを誤認しない）。 */
export function parseMarkdown(src: string): MdDoc {
	const { frontmatter, body } = splitFrontmatter(src.replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n"));
	const { text: brief, lineOf } = condense(body);
	const allLines = body.split("\n");
	const tree = fromMarkdown(brief, { extensions: [gfmTable()], mdastExtensions: [gfmTableFromMarkdown()] });
	const doc: MdDoc = { frontmatter, title: null, sections: [{ name: null, blocks: [] }], tables: [], metaLink: null };
	const link = frontmatter && /^excel-meta:\s*["']?\[\[([^\]|]+)(?:\|[^\]]*)?\]\]/m.exec(frontmatter);
	if (link) doc.metaLink = link[1].trim();

	const levels = tree.children.flatMap((n) => (n.type === "heading" ? [n.depth] : []));
	const sectionLevel = levels.includes(2) ? 2 : levels.filter((l) => l === 1).length > 1 ? 1 : levels.some((l) => l > 2) ? Math.min(...levels.filter((l) => l > 2)) : 2;
	let heading = "";
	for (const node of tree.children) {
		const from = lineOf[(node.position?.start.line ?? 1) - 1];
		const endLine = node.position?.end.line ?? 1;
		const to = (lineOf[endLine] ?? allLines.length) - 1;
		const raw = allLines.slice(from, to + 1).join("\n").trim();
		const condensed = to - from !== endLine - (node.position?.start.line ?? 1);
		const section = doc.sections[doc.sections.length - 1];
		if (node.type === "heading") {
			const setext = !/^\s{0,3}#/.test(raw);
			const inner = node.children.length ? brief.slice(node.children[0].position!.start.offset, node.children[node.children.length - 1].position!.end.offset) : "";
			const name = plain(setext ? raw.split("\n").slice(0, -1).join("\n") : inner);
			heading = name;
			if (node.depth === sectionLevel) {
				doc.sections.push({ name, blocks: [] });
				continue;
			}
			if (node.depth === 1 && doc.title === null) {
				doc.title = name;
				continue;
			}
			section.blocks.push({ kind: "text", raw, lines: [{ text: name, heading: node.depth }], full: name, images: [], wiki: 0, code: false });
		} else if (node.type === "table") {
			const lines = raw.split("\n");
			const rows = lines.filter((_, i) => i !== 1).map((l) => splitRow(l.trim()));
			const width = Math.max(...rows.map((r) => r.length));
			for (const r of rows) while (r.length < width) r.push("");
			const table: MdTable = { kind: "table", index: doc.tables.length, rows, align: node.align ?? [], heading: heading || doc.title || "" };
			doc.tables.push(table);
			section.blocks.push(table);
		} else if (node.type === "blockquote" && /^>\s*\[!excel-(comment|chart|shape)\]/i.test(raw)) {
			continue; // このプラグインが出力した補足情報
		} else if (node.type === "html" && /^<!--[\s\S]*-->$/.test(raw.trim())) {
			continue;
		} else if (node.type === "thematicBreak" || node.type === "definition") {
			continue;
		} else if (node.type === "code") {
			const value = condensed ? raw.split("\n").slice(1, -1).join("\n") : node.value;
			section.blocks.push({ kind: "text", raw, lines: value.split("\n").map((text) => ({ text, heading: 0 })), full: value, images: [], wiki: 0, code: true });
		} else {
			const parsed = raw.split("\n").map((l) => parseInline(node.type === "paragraph" ? l : l.replace(/^(\s*)((?:>\s?)+)/, "$1")));
			const lines = parsed.flatMap((p) => p.text.split("\n")).map((text) => ({ text, heading: 0 })).filter((l) => l.text.trim() !== "");
			const images = parsed.flatMap((p) => p.images);
			if (lines.length || images.length) section.blocks.push({ kind: "text", raw, lines, full: parsed.map((p) => p.text).join("\n"), images, wiki: parsed.reduce((n, p) => n + p.wikiLinks, 0), code: false });
		}
	}
	return doc;
}

export interface MdSummary {
	tables: { index: number; heading: string; rows: number; cols: number; preview: string }[];
	images: string[];
	metaLink: string | null;
	hasFrontmatter: boolean;
	textBlocks: number;
}

export function summarize(doc: MdDoc): MdSummary {
	const images = new Set<string>();
	let textBlocks = 0;
	for (const s of doc.sections) {
		for (const b of s.blocks) {
			if (b.kind === "text") {
				if (b.lines.length) textBlocks++;
				b.images.forEach((i) => images.add(i));
			} else for (const r of b.rows) for (const c of r) if (c.includes("![")) parseInline(c).images.forEach((i) => images.add(i));
		}
	}
	const ours = /^excel-(source|meta):/;
	return {
		tables: doc.tables.map((t) => ({ index: t.index, heading: t.heading, rows: t.rows.length, cols: t.rows[0].length, preview: t.rows[0].map(plain).filter(Boolean).slice(0, 5).join("、") })),
		images: [...images],
		metaLink: doc.metaLink,
		hasFrontmatter: !!doc.frontmatter && doc.frontmatter.split("\n").some((l) => l.trim() && !ours.test(l)),
		textBlocks,
	};
}
