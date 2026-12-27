/**
 * OOXMLの部品（drawing・chart・theme など）を読むための最小限のXMLパーサー。
 * Web Worker内ではDOMParserが使えないため用意している。DTDと外部実体は解釈しない。
 */
export interface XmlNode {
	/** 接頭辞を除いたタグ名 */
	name: string;
	attrs: Record<string, string>;
	children: XmlNode[];
	text: string;
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

export function decodeXml(s: string): string {
	if (!s.includes("&")) return s;
	return s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (all: string, e: string) => {
		if (e[0] !== "#") return ENTITIES[e] ?? all;
		const code = e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
		return code <= 0x10ffff ? String.fromCodePoint(code) : all;
	});
}

export function parseXml(src: string): XmlNode {
	const root: XmlNode = { name: "", attrs: {}, children: [], text: "" };
	const stack = [root];
	let i = 0;
	while (i < src.length) {
		const lt = src.indexOf("<", i);
		const top = stack[stack.length - 1];
		if (lt < 0) break;
		if (lt > i) top.text += decodeXml(src.slice(i, lt));
		if (src.startsWith("<!--", lt)) {
			const end = src.indexOf("-->", lt);
			i = end < 0 ? src.length : end + 3;
			continue;
		}
		if (src.startsWith("<![CDATA[", lt)) {
			const end = src.indexOf("]]>", lt);
			top.text += src.slice(lt + 9, end < 0 ? src.length : end);
			i = end < 0 ? src.length : end + 3;
			continue;
		}
		// 属性値の中の > を終端と誤認しないように引用符を追跡する
		let gt = lt + 1;
		let quote = "";
		for (; gt < src.length; gt++) {
			const ch = src[gt];
			if (quote) {
				if (ch === quote) quote = "";
			} else if (ch === '"' || ch === "'") quote = ch;
			else if (ch === ">") break;
		}
		const tag = src.slice(lt + 1, gt);
		i = gt + 1;
		if (tag[0] === "?" || tag[0] === "!") continue;
		if (tag[0] === "/") {
			if (stack.length > 1) stack.pop();
			continue;
		}
		const selfClose = tag.endsWith("/");
		const nameEnd = tag.search(/[\s/]/);
		const full = nameEnd < 0 ? tag : tag.slice(0, nameEnd);
		const node: XmlNode = { name: full.slice(full.indexOf(":") + 1), attrs: {}, children: [], text: "" };
		if (nameEnd >= 0) {
			for (const m of tag.slice(nameEnd).matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
				node.attrs[m[1]] = decodeXml(m[2] ?? m[3] ?? "");
			}
		}
		top.children.push(node);
		if (!selfClose) stack.push(node);
	}
	return root;
}

export function child(n: XmlNode | undefined, ...path: string[]): XmlNode | undefined {
	let cur = n;
	for (const p of path) cur = cur?.children.find((c) => c.name === p);
	return cur;
}

export function findAll(n: XmlNode, name: string, out: XmlNode[] = []): XmlNode[] {
	for (const c of n.children) {
		if (c.name === name) out.push(c);
		findAll(c, name, out);
	}
	return out;
}
