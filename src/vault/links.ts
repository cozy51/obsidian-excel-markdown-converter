import { type App, TFile, getLinkpath } from "obsidian";
import { decodeUrl, encodeUrl, readDestination } from "../core/inline";
import type { Issue } from "../core/types";
import type { Transaction } from "./files";

export interface LinkTarget {
	file: TFile;
	/** この出力に含まれるシート名（見出し） */
	headings: string[];
}

export interface LinkResult {
	updated: number;
	files: number;
	/** 書き換えられず、元ファイルを消すと切れるリンク */
	unresolved: number;
}

interface Context {
	app: App;
	source: TFile;
	targets: LinkTarget[];
	issues: Issue[];
	result: LinkResult;
}

/** 元ファイルを指すリンクを、同名の別ファイルと区別しながら変換先へのリンクに書き換える。 */
export async function updateLinks(app: App, tx: Transaction, source: TFile, targets: LinkTarget[], issues: Issue[]): Promise<LinkResult> {
	const ctx: Context = { app, source, targets, issues, result: { updated: 0, files: 0, unresolved: 0 } };
	for (const file of app.vault.getMarkdownFiles()) {
		if (file === source || targets.some((t) => t.file === file)) continue;
		const cache = app.metadataCache.getFileCache(file);
		if (!cache) continue;
		const refs = [...(cache.links ?? []), ...(cache.embeds ?? [])].filter((l) => pointsTo(ctx, l.link, file.path)).sort((a, b) => b.position.start.offset - a.position.start.offset);
		const front = (cache.frontmatterLinks ?? []).filter((l) => pointsTo(ctx, l.link, file.path));
		if (!refs.length && !front.length) continue;
		const before = ctx.result.updated;
		await tx.edit(file, (text) => {
			for (const l of refs) {
				const [from, to] = [l.position.start.offset, l.position.end.offset];
				if (text.slice(from, to) !== l.original) {
					fail(ctx, file.path, l.original, "ファイルが編集中のため、位置を特定できません");
					continue;
				}
				const next = rewrite(ctx, l.original, l.link, file.path);
				if (next !== null) text = text.slice(0, from) + next + text.slice(to);
			}
			const end = cache.frontmatterPosition?.end.offset ?? 0;
			let head = text.slice(0, end);
			for (const original of new Set(front.map((l) => l.original))) {
				const link = front.find((l) => l.original === original)!.link;
				if (!head.includes(original)) {
					fail(ctx, file.path, original, "プロパティ内の位置を特定できません");
					continue;
				}
				const next = rewrite(ctx, original, link, file.path);
				if (next !== null) head = head.split(original).join(next);
			}
			return head + text.slice(end);
		});
		if (ctx.result.updated > before) ctx.result.files++;
	}
	for (const file of app.vault.getFiles()) if (file.extension === "canvas") await updateCanvas(ctx, tx, file);
	return ctx.result;
}

function pointsTo(ctx: Context, link: string, from: string): boolean {
	return resolveLink(ctx.app, link, from) === ctx.source;
}

/** Obsidianのリンク解決を使ってリンク先を調べる。URLエンコードされたMarkdownリンクにも対応する。 */
export function resolveLink(app: App, link: string, from: string): TFile | null {
	const path = getLinkpath(link);
	if (!path) return null;
	return app.metadataCache.getFirstLinkpathDest(path, from) ?? app.metadataCache.getFirstLinkpathDest(getLinkpath(decodeUrl(link)), from);
}

function fail(ctx: Context, file: string, link: string, reason: string): null {
	ctx.result.unresolved++;
	ctx.issues.push({ level: "critical", message: `リンクを更新できません（${reason}）: ${file} の ${link}` });
	return null;
}

/** リンク1件を書き換える。表示名・見出し・リンクの書き方（Wiki/Markdown、相対パス）は維持する。 */
function rewrite(ctx: Context, original: string, link: string, from: string): string | null {
	if (ctx.app.metadataCache.getFirstLinkpathDest(getLinkpath(link), from) !== ctx.source) link = decodeUrl(link);
	const path = getLinkpath(link);
	const sub = link.slice(path.length);
	const heading = sub.replace(/^#+/, "").trim();
	let target = ctx.targets.length === 1 ? ctx.targets[0] : undefined;
	if (!target && heading) target = ctx.targets.find((t) => t.headings.includes(heading));
	if (!target) return fail(ctx, from, original, "シートごとに分割したため、変換先を1つに決められません");
	if (heading && target.file.extension === "md" && !target.headings.includes(heading)) ctx.issues.push({ level: "warn", message: `見出し「${heading}」が変換後のファイルにありません: ${from} の ${original}` });
	if (heading && target.file.extension !== "md") ctx.issues.push({ level: "warn", message: `Excelファイル内の見出しへは移動できません（ファイルへのリンクとして更新しました）: ${from} の ${original}` });

	const wiki = /^!?\[\[/.test(original);
	const out = target.file;
	const resolves = (p: string): boolean => ctx.app.metadataCache.getFirstLinkpathDest(p, from) === out;
	const short = (p: string): string => (wiki && out.extension === "md" ? p.replace(/\.md$/i, "") : p);
	const candidates: string[] = [];
	// 保存先フォルダが同じなら、元の書き方（フォルダ付き・相対パス）をそのまま使う
	if (out.parent === ctx.source.parent) candidates.push(short(path.slice(0, path.lastIndexOf("/") + 1) + out.name));
	candidates.push(short(ctx.app.metadataCache.fileToLinktext(out, from, false)), short(out.path));
	const next = candidates.find(resolves);
	if (next === undefined) return fail(ctx, from, original, "変換先のファイルを一意に指定できません");
	if (wiki) {
		const m = /^(!?\[\[)([\s\S]*?)(\\?\|[\s\S]*)?(\]\])$/.exec(original);
		if (!m) return fail(ctx, from, original, "リンクの形式を解釈できません");
		ctx.result.updated++;
		return `${m[1]}${next}${sub}${m[3] ?? ""}${m[4]}`;
	}
	const open = original.lastIndexOf("](");
	const dest = open < 0 ? null : readDestination(original, open + 2);
	if (!dest || getLinkpath(decodeUrl(dest.url)) !== path) return fail(ctx, from, original, "リンクの形式を解釈できません");
	const url = original[dest.start] === "<" ? `<${next}${sub}>` : encodeUrl(next).replace(/%2F/g, "/") + encodeUrl(sub);
	ctx.result.updated++;
	return original.slice(0, dest.start) + url + original.slice(dest.end);
}

interface CanvasNode {
	type?: string;
	file?: string;
	text?: string;
}

async function updateCanvas(ctx: Context, tx: Transaction, file: TFile): Promise<void> {
	const src = await ctx.app.vault.cachedRead(file);
	let data: { nodes?: CanvasNode[] };
	try {
		data = JSON.parse(src || "{}") as { nodes?: CanvasNode[] };
	} catch {
		return;
	}
	const before = ctx.result.updated;
	for (const n of data.nodes ?? []) {
		if (n.type === "file" && n.file === ctx.source.path) {
			if (ctx.targets.length === 1) {
				n.file = ctx.targets[0].file.path;
				ctx.result.updated++;
			} else fail(ctx, file.path, n.file, "シートごとに分割したため、変換先を1つに決められません");
		} else if (n.type === "text" && n.text) {
			n.text = n.text.replace(/!?\[\[([^\]|\n]+)(?:\|[^\]\n]*)?\]\]/g, (all: string, link: string) => (pointsTo(ctx, link, file.path) ? (rewrite(ctx, all, link, file.path) ?? all) : all));
		}
	}
	if (ctx.result.updated === before) return;
	ctx.result.files++;
	await tx.edit(file, (t) => (t === src ? JSON.stringify(data, null, "\t") : t));
}

/** 元ファイルを参照しているノートの数（変換前の確認画面用）。 */
export function countBacklinks(app: App, source: TFile): number {
	return Object.values(app.metadataCache.resolvedLinks).filter((r) => r[source.path]).length;
}
