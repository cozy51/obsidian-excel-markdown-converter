import { unzipSync } from "fflate";
import { addr } from "./a1";
import type { Anchor, ChartInfo, ImageData, ImagePlacement, Issue, ShapeInfo, TablePart } from "./types";
import { readTable } from "./tables";
import { type XmlNode, child, findAll, parseXml } from "./xml";

export interface SheetParts {
	name: string;
	images: ImagePlacement[];
	charts: ChartInfo[];
	shapes: ShapeInfo[];
	tables: TablePart[];
}

export interface PackageInfo {
	sheets: Map<string, SheetParts>;
	images: ImageData[];
	theme: string[];
	themeXml?: string;
	issues: Issue[];
}

const CHART_TYPES: Record<string, string> = {
	barChart: "棒グラフ", bar3DChart: "3D棒グラフ", lineChart: "折れ線グラフ", line3DChart: "3D折れ線グラフ", pieChart: "円グラフ", pie3DChart: "3D円グラフ",
	doughnutChart: "ドーナツグラフ", areaChart: "面グラフ", area3DChart: "3D面グラフ", scatterChart: "散布図", bubbleChart: "バブルチャート", radarChart: "レーダーチャート",
	stockChart: "株価チャート", surfaceChart: "等高線グラフ", surface3DChart: "3D等高線グラフ", ofPieChart: "補助円グラフ",
};

function resolve(base: string, target: string): string {
	if (target.startsWith("/")) return target.slice(1);
	const parts = base.split("/").slice(0, -1);
	for (const p of target.split("/")) {
		if (p === "..") parts.pop();
		else if (p !== ".") parts.push(p);
	}
	return parts.join("/");
}

/** 画像・グラフ・図形・テーブルと、変換で失われる要素を調べる。マクロや外部接続は検出のみで実行しない。 */
export function inspectPackage(bytes: Uint8Array): PackageInfo {
	const names: string[] = [];
	// 解凍後サイズが異常に大きい部品（zip爆弾）は展開しない
	const files = unzipSync(bytes, {
		filter: (f) => {
			names.push(f.name);
			return f.originalSize < 200 * 1024 * 1024 && /^xl\/(workbook\.xml|_rels\/|worksheets\/_rels\/|drawings\/|charts\/|media\/|theme\/|tables\/)/.test(f.name);
		},
	});
	const decoder = new TextDecoder();
	const xml = (path: string): XmlNode | null => (files[path] ? parseXml(decoder.decode(files[path])) : null);
	const rels = (part: string): Map<string, { type: string; path: string; external: boolean }> => {
		const at = part.lastIndexOf("/");
		const doc = xml(`${part.slice(0, at)}/_rels${part.slice(at)}.rels`);
		const map = new Map<string, { type: string; path: string; external: boolean }>();
		for (const r of child(doc ?? undefined, "Relationships")?.children ?? []) {
			const external = r.attrs.TargetMode === "External";
			map.set(r.attrs.Id, { type: (r.attrs.Type ?? "").split("/").pop() ?? "", external, path: external ? r.attrs.Target : resolve(part, r.attrs.Target ?? "") });
		}
		return map;
	};

	const info: PackageInfo = { sheets: new Map(), images: [], theme: [], issues: [] };
	const imageIndex = new Map<string, number>();
	const imageOf = (path: string): number | null => {
		const known = imageIndex.get(path);
		if (known !== undefined) return known;
		const data = files[path];
		if (!data) return null;
		const ext = (path.split(".").pop() ?? "png").toLowerCase();
		info.images.push({ ext: imageType(data) ?? (ext === "jpg" ? "jpeg" : ext), bytes: data.slice() });
		imageIndex.set(path, info.images.length - 1);
		return info.images.length - 1;
	};

	const theme = xml("xl/theme/theme1.xml");
	const scheme = theme && findAll(theme, "clrScheme")[0];
	if (scheme) {
		const colors = scheme.children.map((c) => c.children[0]?.attrs.lastClr ?? c.children[0]?.attrs.val ?? "000000");
		// Excelの theme 番号は lt1, dk1, lt2, dk2, … の順
		info.theme = [colors[1], colors[0], colors[3], colors[2], ...colors.slice(4)];
	}

	if (theme) {
		const src = decoder.decode(files["xl/theme/theme1.xml"]);
		const parts = ["clrScheme", "fontScheme", "fmtScheme"].map((k) => new RegExp(`<a:${k}\\b[\\s\\S]*?</a:${k}>`).exec(src)?.[0]);
		// ほかの部品（背景画像など）を参照するテーマは、そのままでは移せない
		if (parts.every((p) => p !== undefined && !/\sr:\w+=/.test(p))) {
			info.themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements>${parts.join("")}</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
		}
	}

	const wbRels = rels("xl/workbook.xml");
	const unsupported = new Set<string>();
	for (const s of findAll(xml("xl/workbook.xml") ?? parseXml(""), "sheet")) {
		const rel = wbRels.get(s.attrs["r:id"] ?? Object.entries(s.attrs).find(([k]) => k.endsWith(":id"))?.[1] ?? "");
		const sheet: SheetParts = { name: s.attrs.name ?? "", images: [], charts: [], shapes: [], tables: [] };
		if (!rel) continue;
		if (rel.type !== "worksheet") {
			info.issues.push({ level: "critical", message: `シート「${sheet.name}」は${rel.type === "chartsheet" ? "グラフシート" : "特殊なシート"}のため変換できません。` });
			continue;
		}
		info.sheets.set(sheet.name, sheet);
		for (const r of rels(rel.path).values()) {
			if (r.type === "table") {
				const t = child(xml(r.path) ?? undefined, "table");
				if (t) sheet.tables.push(readTable(t, decoder.decode(files[r.path])));
			}
			if (r.type !== "drawing") continue;
			const drawing = child(xml(r.path) ?? undefined, "wsDr");
			const dRels = rels(r.path);
			for (const a of drawing?.children ?? []) readAnchor(a, dRels);
		}

		function readAnchor(a: XmlNode, dRels: ReturnType<typeof rels>): void {
			if (a.name === "AlternateContent") {
				for (const c of child(a, "Choice")?.children ?? []) readAnchor(c, dRels);
				return;
			}
			const num = (n: XmlNode | undefined, k: string): number => Number(child(n, k)?.text ?? 0) || 0;
			const point = (n: XmlNode | undefined): Anchor => ({ col: num(n, "col"), row: num(n, "row"), colOff: num(n, "colOff"), rowOff: num(n, "rowOff") });
			const from = point(child(a, "from"));
			const cell = addr(from.row + 1, from.col + 1);
			const toNode = child(a, "to");
			const extNode = child(a, "ext");
			const visit = (n: XmlNode, inGroup: boolean): void => {
				if (n.name === "Fallback") return;
				if (n.name === "pic") {
					const id = Object.entries(findAll(n, "blip")[0]?.attrs ?? {}).find(([k]) => k.endsWith("embed"))?.[1];
					const target = id ? dRels.get(id) : undefined;
					const image = target && !target.external ? imageOf(target.path) : null;
					const props = findAll(n, "cNvPr")[0];
					if (image === null) unsupported.add("外部リンク画像（ファイルに埋め込まれていない画像）");
					else {
						if (inGroup) unsupported.add("グループ化された画像の配置（画像自体は抽出します）");
						const p: ImagePlacement = { image, name: props?.attrs.name ?? "", from };
						if (toNode) p.to = point(toNode);
						if (extNode) p.ext = { width: Math.round(Number(extNode.attrs.cx) / 9525), height: Math.round(Number(extNode.attrs.cy) / 9525) };
						sheet.images.push(p);
					}
					return;
				}
				if (n.name === "sp" || n.name === "cxnSp") {
					const body = child(n, "txBody");
					const text = (body?.children ?? []).filter((p) => p.name === "p").map((p) => findAll(p, "t").map((t) => t.text).join("")).join("\n").trim();
					sheet.shapes.push({ name: findAll(n, "cNvPr")[0]?.attrs.name ?? "図形", text, cell });
					return;
				}
				if (n.name === "graphicFrame") {
					const chartId = Object.entries(findAll(n, "chart")[0]?.attrs ?? {}).find(([k]) => k.endsWith(":id"))?.[1];
					const doc = chartId ? xml(dRels.get(chartId)?.path ?? "") : null;
					if (doc) sheet.charts.push(readChart(doc, cell));
					else sheet.shapes.push({ name: findAll(n, "cNvPr")[0]?.attrs.name ?? "SmartArt等", text: "", cell });
					return;
				}
				for (const c of n.children) visit(c, inGroup || n.name === "grpSp");
			};
			for (const c of a.children) visit(c, false);
		}
	}

	const has = (re: RegExp): boolean => names.some((n) => re.test(n));
	const lost = (cond: boolean, message: string, level: Issue["level"] = "critical"): void => {
		if (cond) info.issues.push({ level, message });
	};
	lost(has(/vbaProject\.bin$/i), "VBAマクロは変換されません（マクロは実行していません）。");
	lost(has(/^xl\/pivotTables\//), "ピボットテーブルは表示中の値のみ変換され、集計機能は失われます。");
	lost(has(/^xl\/(connections\.xml|queryTables\/)/), "外部データ接続は変換されません。");
	lost(has(/^xl\/externalLinks\//), "別のブックを参照する数式は、保存されている計算結果の値に置き換わります。");
	lost(has(/^xl\/(embeddings|activeX|ctrlProps)\//), "埋め込みオブジェクト・フォームコントロールは変換されません。");
	lost(has(/^xl\/(slicers|timelines)\//), "スライサー・タイムラインは変換されません。");
	lost(has(/^xl\/richData\//), "セル内画像・リッチデータ型は変換されません。");
	lost(has(/^xl\/threadedComments\//), "スレッド形式のコメントは通常のメモとして変換されます。", "warn");
	for (const u of unsupported) info.issues.push({ level: "warn", message: `${u}は完全には保持できません。` });
	return info;
}

function readChart(doc: XmlNode, cell: string): ChartInfo {
	const plot = findAll(doc, "plotArea")[0];
	const kinds = (plot?.children ?? []).filter((c) => c.name.endsWith("Chart"));
	const chart = findAll(doc, "chart")[0];
	const title = child(chart, "title");
	return {
		type: kinds.map((k) => CHART_TYPES[k.name] ?? k.name).join("＋") || "グラフ",
		title: title ? (findAll(title, "t").length ? findAll(title, "t") : findAll(title, "v")).map((t) => t.text).join("") : "",
		series: kinds.flatMap((k) =>
			k.children.filter((c) => c.name === "ser").map((s) => {
				const tx = child(s, "tx");
				const val = child(s, "val") ?? child(s, "yVal");
				return { name: tx ? (findAll(tx, "v")[0]?.text ?? "") : "", ref: val ? (findAll(val, "f")[0]?.text ?? "") : "" };
			})
		),
		cell,
	};
}

/* ---------- 色 ---------- */

const INDEXED = (
	"000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF " +
	"800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF " +
	"000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 " +
	"3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333"
).split(" ");

function applyTint(hex: string, tint: number): string {
	if (!tint) return hex;
	const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
	const max = Math.max(r, g, b);
	const min = Math.min(r, g, b);
	let l = (max + min) / 2;
	const d = max - min;
	const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
	const h = d === 0 ? 0 : max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
	l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
	const c = (1 - Math.abs(2 * l - 1)) * s;
	const x = c * (1 - Math.abs((h % 2) - 1));
	const m = l - c / 2;
	const rgb = h < 1 ? [c, x, 0] : h < 2 ? [x, c, 0] : h < 3 ? [0, c, x] : h < 4 ? [0, x, c] : h < 5 ? [x, 0, c] : [c, 0, x];
	return rgb.map((v) => Math.round(Math.min(1, Math.max(0, v + m)) * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
}

/** テーマ色・索引色を実際のARGB値へ置き換える（別のブックへ移しても見た目が変わらないようにする）。 */
export function resolveColors<T>(value: T, theme: string[]): T {
	if (Array.isArray(value)) return value.map((v: unknown) => resolveColors(v, theme)) as T;
	if (value === null || typeof value !== "object") return value;
	const o = value as Record<string, unknown>;
	const tint = typeof o.tint === "number" ? o.tint : 0;
	if (typeof o.theme === "number" && theme[o.theme]) return { argb: "FF" + applyTint(theme[o.theme], tint).toUpperCase() } as T;
	if (typeof o.indexed === "number" && o.indexed < 64) return { argb: "FF" + INDEXED[o.indexed] } as T;
	return Object.fromEntries(Object.entries(o).map(([k, v]) => [k, resolveColors(v, theme)])) as T;
}

/** 画像の形式を内容から判定する。Excelは貼り付けた画像を image1.tmp のような名前で保存することがある。 */
export function imageType(b: Uint8Array): string | null {
	const starts = (sig: number[], at = 0): boolean => sig.every((x, i) => b[at + i] === x);
	if (starts([0x89, 0x50, 0x4e, 0x47])) return "png";
	if (starts([0xff, 0xd8, 0xff])) return "jpeg";
	if (starts([0x47, 0x49, 0x46, 0x38])) return "gif";
	if (starts([0x52, 0x49, 0x46, 0x46]) && starts([0x57, 0x45, 0x42, 0x50], 8)) return "webp";
	if (starts([0x49, 0x49, 0x2a, 0]) || starts([0x4d, 0x4d, 0, 0x2a])) return "tiff";
	if (starts([1, 0, 0, 0]) && starts([0x20, 0x45, 0x4d, 0x46], 40)) return "emf";
	if (starts([0xd7, 0xcd, 0xc6, 0x9a])) return "wmf";
	if (starts([0x42, 0x4d])) return "bmp";
	return null;
}
