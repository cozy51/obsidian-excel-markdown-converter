import type { TextRun } from "./types";

const PUNCT = /[!-/:-@[-`{-~]/;

/** セルや段落の文字列を、表示結果が元の文字列と同じになるMarkdownへエスケープする。 */
export function escapeInline(src: string): string {
	return escapeChars(src).join("");
}

/** 1文字（UTF-16単位）ごとのエスケープ結果。部分書式で区切る場合も、前後の文字を考慮できるようにする。 */
export function escapeChars(src: string): string[] {
	const dollars = src.split("$").length > 2;
	const out: string[] = [];
	for (let i = 0; i < src.length; i++) {
		const ch = src[i];
		const prev = src[i - 1] ?? "";
		const next = src[i + 1] ?? "";
		let esc = false;
		switch (ch) {
			case "\\":
				esc = next === "" || next === "\n" || PUNCT.test(next);
				break;
			case "|":
			case "*":
			case "`":
			case "[":
				esc = true;
				break;
			case "_":
				esc = !(/[\p{L}\p{N}]/u.test(prev) && /[\p{L}\p{N}]/u.test(next));
				break;
			case "~":
			case "%":
				esc = next === ch || prev === ch;
				break;
			case "=":
				// 行頭の = はPower Tablesが数式とみなすため必ずエスケープする
				esc = next === ch || prev === ch || /(^|\n)\s*$/.test(src.slice(0, i));
				break;
			case "<":
				esc = /[A-Za-z/!?]/.test(next);
				break;
			case "&":
				esc = /^&(#x?[0-9a-fA-F]+|\w+);/.test(src.slice(i, i + 12));
				break;
			case "#":
				esc = (prev === "" || /\s/.test(prev)) && next !== "" && !/[\s#]/.test(next);
				break;
			case "$":
				esc = dollars;
				break;
			case "^":
				esc = prev === "[" || prev === " " || prev === "";
				break;
		}
		out.push(ch === "\n" ? "<br>" : esc ? "\\" + ch : ch);
	}
	return out;
}

/** セル内改行を <br> に置き換え、表を崩さない1行のMarkdownにする。 */
export function escapeCell(src: string): string {
	return escapeInline(src.replace(/\r\n?/g, "\n"));
}

/** 段落として出力する場合の行頭記号もエスケープする。 */
export function escapeParagraph(src: string): string {
	return escapeCell(src.trim()).replace(/^([-+>#]|\d+(?=[.)]))/, (m) => (/\d/.test(m) ? m + "\\" : "\\" + m));
}

export function encodeUrl(url: string): string {
	return url.replace(/[\s|()<>\\"`*]/g, (c) => (c === "(" || c === ")" || c === "*" ? "%" + c.charCodeAt(0).toString(16).toUpperCase() : encodeURIComponent(c)));
}

interface Flags {
	bold?: boolean;
	italic?: boolean;
	strike?: boolean;
	underline?: boolean;
}

export interface InlineResult {
	text: string;
	runs: TextRun[] | null;
	/** セル全体に共通する装飾 */
	font: Flags;
	links: { text: string; url: string }[];
	/** 画像の参照先（埋め込みリンク） */
	images: string[];
	/** 画像の表示名 */
	wikiLinks: number;
}

const NAMED: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: "\u00a0", copy: "©", reg: "®", yen: "¥", times: "×", deg: "°", plusmn: "±", micro: "µ" };
const IMAGE_EXT = /\.(png|jpe?g|gif|bmp|svg|webp|avif|tiff?|emf|wmf)$/i;
const TAGS: Record<string, keyof Flags | ""> = {
	b: "bold", strong: "bold", i: "italic", em: "italic", s: "strike", del: "strike", strike: "strike", u: "underline", ins: "underline",
	mark: "", span: "", font: "", sub: "", sup: "", small: "", kbd: "", center: "", p: "", div: "",
};
const MARKS: [string, keyof Flags | ""][] = [["**", "bold"], ["__", "bold"], ["~~", "strike"], ["==", ""], ["*", "italic"], ["_", "italic"]];

function closing(src: string, from: number, open: string, close: string): number {
	let depth = 1;
	for (let i = from; i < src.length; i++) {
		if (src[i] === "\\") i++;
		else if (src[i] === close && --depth === 0) return i;
		else if (src[i] === open) depth++;
	}
	return -1;
}

/** エスケープされていない記号の位置を探す。 */
function findMark(src: string, mark: string, from: number): number {
	for (let i = from; i <= src.length - mark.length; i++) {
		if (src[i] === "\\") i++;
		else if (src[i] === "`") {
			const end = src.indexOf("`", i + 1);
			if (end > 0) i = end;
		} else if (src.startsWith(mark, i) && !/\s/.test(src[i - 1] ?? " ")) return i;
	}
	return -1;
}

export function decodeUrl(url: string): string {
	try {
		return decodeURI(url).replace(/%(28|29|2A|7C|23|3F)/gi, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
	} catch {
		return url;
	}
}

/** `(url "title")` を読み取る。i は開き括弧の次の位置。 */
export function readDestination(src: string, i: number): { start: number; end: number; url: string; close: number } | null {
	while (src[i] === " ") i++;
	if (src[i] === "<") {
		const e = src.indexOf(">", i);
		const close = e < 0 ? -1 : src.indexOf(")", e);
		return close < 0 ? null : { start: i, end: e + 1, url: src.slice(i + 1, e), close };
	}
	const close = closing(src, i, "(", ")");
	if (close < 0) return null;
	const body = src.slice(i, close);
	const title = /\s+(?:"[^"]*"|'[^']*')\s*$/.exec(body);
	const end = title ? i + title.index : i + body.trimEnd().length;
	return { start: i, end, url: src.slice(i, end), close };
}

/** インラインMarkdownを、表示される文字列と装飾・リンク・画像に分解する。 */
export function parseInline(src: string): InlineResult {
	const chars: { ch: string; f: Flags }[] = [];
	const links: InlineResult["links"] = [];
	const images: string[] = [];
	let wikiLinks = 0;

	const push = (s: string, f: Flags): void => {
		for (const ch of s) chars.push({ ch, f });
	};
	const walk = (s: string, base: Flags): void => {
		let f = base;
		const stack: { tag: string; prev: Flags }[] = [];
		let i = 0;
		while (i < s.length) {
			const ch = s[i];
			const rest = s.slice(i);
			if (ch === "\\" && i + 1 < s.length && PUNCT.test(s[i + 1])) {
				push(s[i + 1], f);
				i += 2;
				continue;
			}
			if (ch === "<") {
				const br = /^<br\s*\/?>/i.exec(rest);
				if (br) {
					push("\n", f);
					i += br[0].length;
					continue;
				}
				if (rest.startsWith("<!--")) {
					const e = s.indexOf("-->", i);
					i = e < 0 ? s.length : e + 3;
					continue;
				}
				const auto = /^<((?:https?|mailto|ftp|file):[^\s>]+)>/.exec(rest);
				if (auto) {
					links.push({ text: auto[1], url: auto[1] });
					push(auto[1], f);
					i += auto[0].length;
					continue;
				}
				const tag = /^<(\/?)([a-zA-Z]+)(?:\s(?:"[^"]*"|'[^']*'|[^>"'])*)?>/.exec(rest);
				const kind = tag ? TAGS[tag[2].toLowerCase()] : undefined;
				if (tag && kind !== undefined) {
					const name = tag[2].toLowerCase();
					if (tag[1]) {
						const at = stack.map((x) => x.tag).lastIndexOf(name);
						if (at >= 0) f = stack.splice(at)[0].prev;
					} else {
						stack.push({ tag: name, prev: f });
						if (kind) f = { ...f, [kind]: true };
					}
					i += tag[0].length;
					continue;
				}
			}
			if (ch === "&") {
				const m = /^&(#x[0-9a-fA-F]{1,6}|#\d{1,7}|\w{2,8});/.exec(rest);
				if (m) {
					const e = m[1];
					const code = e[0] !== "#" ? -1 : e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
					const val = code >= 0 ? (code <= 0x10ffff ? String.fromCodePoint(code) : undefined) : NAMED[e];
					if (val !== undefined) {
						push(val, f);
						i += m[0].length;
						continue;
					}
				}
			}
			if (ch === "`") {
				const ticks = /^`+/.exec(rest)![0];
				const e = s.indexOf(ticks, i + ticks.length);
				if (e > 0) {
					push(s.slice(i + ticks.length, e).replace(/\\\|/g, "|").replace(/^ (.*) $/, "$1"), f);
					i = e + ticks.length;
					continue;
				}
			}
			if (rest.startsWith("%%")) {
				const e = s.indexOf("%%", i + 2);
				if (e > 0) {
					i = e + 2;
					continue;
				}
			}
			const embed = rest.startsWith("![");
			if (rest.startsWith("[[") || rest.startsWith("![[")) {
				const start = i + (embed ? 3 : 2);
				const e = s.indexOf("]]", start);
				if (e > 0) {
					const body = s.slice(start, e).replace(/\\\|/g, "|");
					const bar = body.indexOf("|");
					const target = bar < 0 ? body : body.slice(0, bar);
					if (embed && IMAGE_EXT.test(target.split("#")[0])) images.push(target);
					else {
						wikiLinks++;
						push(bar < 0 ? target : body.slice(bar + 1), f);
					}
					i = e + 2;
					continue;
				}
			}
			if (ch === "[" || embed) {
				const start = i + (embed ? 2 : 1);
				const e = closing(s, start, "[", "]");
				const dest = e > 0 && s[e + 1] === "(" ? readDestination(s, e + 2) : null;
				if (dest) {
					const url = decodeUrl(dest.url.replace(/\\([!-/:-@[-`{-~])/g, "$1"));
					if (embed) {
						if (/^https?:/i.test(url)) {
							links.push({ text: s.slice(start, e) || url, url });
							push(s.slice(start, e) || url, f);
						} else images.push(url);
					} else {
						const from = chars.length;
						walk(s.slice(start, e), f);
						links.push({ text: chars.slice(from).map((c) => c.ch).join(""), url });
					}
					i = dest.close + 1;
					continue;
				}
			}
			const mark = MARKS.find(([m]) => rest.startsWith(m));
			if (mark && !/\s/.test(s[i + mark[0].length] ?? " ")) {
				const [m, kind] = mark;
				const wordInside = m[0] === "_" && /[\p{L}\p{N}]/u.test(s[i - 1] ?? "");
				const e = wordInside ? -1 : findMark(s, m, i + m.length);
				if (e > i + m.length) {
					walk(s.slice(i + m.length, e), kind ? { ...f, [kind]: true } : f);
					i = e + m.length;
					continue;
				}
				push(m, f);
				i += m.length;
				continue;
			}
			push(ch, f);
			i++;
		}
	};
	// 全角スペースはセルの内容なので残す
	walk(src.replace(/^[ \t]+|[ \t]+$/g, ""), {});
	while (chars.length && /^[ \t]$/.test(chars[chars.length - 1].ch)) chars.pop();
	while (chars.length && /^[ \t]$/.test(chars[0].ch)) chars.shift();

	const text = chars.map((c) => c.ch).join("");
	const key = (f: Flags): string => `${f.bold ? 1 : 0}${f.italic ? 1 : 0}${f.strike ? 1 : 0}${f.underline ? 1 : 0}`;
	const groups: { text: string; f: Flags }[] = [];
	for (const c of chars) {
		const last = groups[groups.length - 1];
		if (last && key(last.f) === key(c.f)) last.text += c.ch;
		else groups.push({ text: c.ch, f: c.f });
	}
	if (groups.length <= 1) return { text, runs: null, font: groups[0]?.f ?? {}, links, images, wikiLinks };
	return {
		text,
		runs: groups.map((g) => (key(g.f) === "0000" ? { text: g.text } : { text: g.text, font: { ...g.f } })),
		font: {},
		links,
		images,
		wikiLinks,
	};
}

/* ---------- Power Tables のセル形式 ---------- */

export interface PtbCell {
	bg: string | null;
	fg: string | null;
	formula: string | null;
	fmt: string | null;
	inner: string;
}

/**
 * Power Tables（MIT, © 2026 Power Plugins）が使うセルの包み
 * `<span class="ptb" data-f="=…" style="…">値</span>` を読み取る。
 */
export function parsePtb(raw: string): PtbCell {
	const src = raw.replace(/^[ \t]+|[ \t]+$/g, "");
	const m = /^<span class="ptb[^"]*"((?:\s+[a-z-]+="[^"]*")*)\s*>([\s\S]*)<\/span>$/.exec(src);
	if (!m) return { bg: null, fg: null, formula: null, fmt: null, inner: src };
	const attr = (n: string): string | null => new RegExp(`(?:^|\\s)${n}="([^"]*)"`).exec(m[1])?.[1] ?? null;
	const style = attr("style") ?? "";
	return {
		bg: /background(?:-color)?:\s*([^;]+)/.exec(style)?.[1].trim() ?? null,
		fg: /(?:^|;)\s*color:\s*([^;]+)/.exec(style)?.[1].trim() ?? null,
		formula: attr("data-f"),
		fmt: attr("data-fmt"),
		inner: m[2],
	};
}

export function buildPtb(c: PtbCell): string {
	let attrs = "";
	if (c.formula) attrs += ` data-f="${c.formula}"`;
	if (c.fmt) attrs += ` data-fmt="${c.fmt}"`;
	const style = [c.bg && `background:${shortHex(c.bg)}`, c.fg && `color:${shortHex(c.fg)}`].filter(Boolean).join(";");
	if (style) attrs += ` style="${style}"`;
	return attrs ? `<span class="ptb"${attrs}>${c.inner}</span>` : c.inner;
}

function shortHex(c: string): string {
	const m = /^#(.)\1(.)\2(.)\3$/.exec(c);
	return (m ? `#${m[1]}${m[2]}${m[3]}` : c).toUpperCase();
}

/** #RGB / #RRGGBB / rgb() を ARGB へ。その他の色指定は null。 */
export function toArgb(color: string | null): string | null {
	if (!color) return null;
	let m = /^#([0-9a-f]{3})$/i.exec(color);
	if (m) return ("FF" + [...m[1]].map((x) => x + x).join("")).toUpperCase();
	m = /^#([0-9a-f]{6})$/i.exec(color);
	if (m) return ("FF" + m[1]).toUpperCase();
	m = /^rgb\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)\s*\)$/i.exec(color);
	return m ? ("FF" + m.slice(1, 4).map((x) => Math.min(255, Number(x)).toString(16).padStart(2, "0")).join("")).toUpperCase() : null;
}
