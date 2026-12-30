/** Vault層のテスト用に、Obsidianの公開APIのうち使用する部分だけをメモリ上で再現する。実機の代わりにはならない。 */
export class TAbstractFile {
	path = "";
	name = "";
	parent: TFolder | null = null;
}
export class TFile extends TAbstractFile {
	basename = "";
	extension = "";
	stat = { ctime: 0, mtime: 0, size: 0 };
	data = new Uint8Array();
}
export class TFolder extends TAbstractFile {
	children: TAbstractFile[] = [];
	isRoot(): boolean {
		return this.path === "/";
	}
}

export const Platform = { isMobile: false };
export const normalizePath = (p: string): string => p.replace(/[\\/]+/g, "/").replace(/^\/+|\/+$/g, "").normalize("NFC") || "/";
export const getLinkpath = (l: string): string => l.split("#")[0].trim();

let clock = 1;
const enc = new TextEncoder();
const dec = new TextDecoder();

export class Vault {
	root = Object.assign(new TFolder(), { path: "/" });
	files = new Map<string, TAbstractFile>([["/", this.root]]);
	trashed: { path: string; system: boolean }[] = [];
	deleted: string[] = [];
	/** 指定したパスへの書き込みを失敗させる */
	failOn: ((op: string, path: string) => boolean) | null = null;

	getRoot(): TFolder {
		return this.root;
	}
	private guard(op: string, path: string): void {
		if (this.failOn?.(op, path)) throw new Error(`書き込みエラー: ${path}`);
	}
	private attach(f: TAbstractFile, path: string): void {
		const at = path.lastIndexOf("/");
		const parent = this.files.get(at < 0 ? "/" : path.slice(0, at));
		if (!(parent instanceof TFolder)) throw new Error(`ENOENT: ${path}`);
		f.path = path;
		f.name = path.slice(at + 1);
		f.parent = parent;
		if (f instanceof TFile) {
			const dot = f.name.lastIndexOf(".");
			f.basename = f.name.slice(0, dot);
			f.extension = f.name.slice(dot + 1);
		}
		parent.children.push(f);
		this.files.set(path, f);
	}
	private detach(f: TAbstractFile): void {
		this.files.delete(f.path);
		f.parent!.children = f.parent!.children.filter((c) => c !== f);
	}
	getAbstractFileByPath(p: string): TAbstractFile | null {
		return this.files.get(p) ?? null;
	}
	getFiles(): TFile[] {
		return [...this.files.values()].filter((f): f is TFile => f instanceof TFile);
	}
	getMarkdownFiles(): TFile[] {
		return this.getFiles().filter((f) => f.extension === "md");
	}
	createFolder(p: string): Promise<void> {
		this.attach(new TFolder(), p);
		return Promise.resolve();
	}
	async createBinary(p: string, d: ArrayBuffer): Promise<TFile> {
		this.guard("create", p);
		if (this.files.has(p)) throw new Error("File already exists.");
		const f = new TFile();
		this.attach(f, p);
		await this.modifyBinary(f, d);
		return f;
	}
	create(p: string, d: string): Promise<TFile> {
		return this.createBinary(p, enc.encode(d).buffer);
	}
	modifyBinary(f: TFile, d: ArrayBuffer): Promise<void> {
		this.guard("modify", f.path);
		f.data = new Uint8Array(d.slice(0));
		f.stat = { ...f.stat, mtime: clock++, size: d.byteLength };
		return Promise.resolve();
	}
	modify(f: TFile, d: string): Promise<void> {
		return this.modifyBinary(f, enc.encode(d).buffer);
	}
	async process(f: TFile, fn: (t: string) => string): Promise<string> {
		const t = fn(dec.decode(f.data));
		await this.modify(f, t);
		return t;
	}
	read(f: TFile): Promise<string> {
		return Promise.resolve(dec.decode(f.data));
	}
	cachedRead(f: TFile): Promise<string> {
		return this.read(f);
	}
	readBinary(f: TFile): Promise<ArrayBuffer> {
		return Promise.resolve(f.data.slice().buffer);
	}
	rename(f: TAbstractFile, p: string): Promise<void> {
		this.guard("rename", p);
		this.detach(f);
		this.attach(f, p);
		return Promise.resolve();
	}
	delete(f: TAbstractFile): Promise<void> {
		this.detach(f);
		this.deleted.push(f.path);
		return Promise.resolve();
	}
	trash(f: TAbstractFile, system: boolean): Promise<void> {
		this.guard("trash", f.path);
		this.detach(f);
		this.trashed.push({ path: f.path, system });
		return Promise.resolve();
	}
}

type Ref = { link: string; original: string; position: { start: { offset: number }; end: { offset: number } } };

export class MetadataCache {
	constructor(private vault: Vault) {}

	getFileCache(f: TFile): { links: Ref[]; embeds: Ref[]; frontmatterLinks?: { key: string; link: string; original: string }[]; frontmatterPosition?: { start: { offset: number }; end: { offset: number } } } | null {
		const text = dec.decode(f.data);
		const fm = /^---\n[\s\S]*?\n---/.exec(text);
		const start = fm?.[0].length ?? 0;
		const refs: Ref[] = [];
		for (const m of text.slice(start).matchAll(/`[^`\n]*`|(!?\[\[)([^\]|\n]+?)(?:\\?\|[^\]\n]*)?\]\]|!?\[[^\]\n]*\]\((<[^>\n]+>|(?:[^()\s]|\([^()\s]*\))+)(?:\s+"[^"]*")?\)/g)) {
			if (m[0].startsWith("`")) continue;
			let link = m[2];
			if (link === undefined) {
				if (/^<?[a-z]+:/i.test(m[3])) continue;
				link = decodeURI(m[3].replace(/^<|>$/g, ""));
			}
			const o = start + m.index;
			refs.push({ link, original: m[0], position: { start: { offset: o }, end: { offset: o + m[0].length } } });
		}
		const frontmatterLinks = [...(fm?.[0] ?? "").matchAll(/^([^\s:]+):.*?(\[\[([^\]|]+)(?:\|[^\]]*)?\]\])/gm)].map((m) => ({ key: m[1], original: m[2], link: m[3] }));
		return {
			links: refs.filter((r) => !r.original.startsWith("!")), embeds: refs.filter((r) => r.original.startsWith("!")), frontmatterLinks,
			frontmatterPosition: fm ? { start: { offset: 0 }, end: { offset: start } } : undefined,
		};
	}
	getFirstLinkpathDest(link: string, from: string): TFile | null {
		const dir = from.includes("/") ? from.slice(0, from.lastIndexOf("/")) : "";
		const get = (p: string): TFile | null => {
			const f = this.vault.files.get(p) ?? this.vault.files.get(p + ".md");
			return f instanceof TFile ? f : null;
		};
		if (/^\.\.?\//.test(link)) {
			const parts = dir ? dir.split("/") : [];
			for (const x of link.split("/")) {
				if (x === "..") parts.pop();
				else if (x !== ".") parts.push(x);
			}
			return get(parts.join("/"));
		}
		const exact = get(link.replace(/^\//, ""));
		if (exact && link.includes("/")) return exact;
		const l = link.toLowerCase();
		const hits = this.vault.getFiles().filter((f) => [f.path.toLowerCase(), f.path.toLowerCase().replace(/\.md$/, "")].some((p) => p === l || p.endsWith("/" + l)));
		return hits.find((f) => (f.parent!.path === "/" ? "" : f.parent!.path) === dir) ?? hits.sort((a, b) => a.path.length - b.path.length)[0] ?? null;
	}
	fileToLinktext(f: TFile, from: string, omit = true): string {
		const same = this.vault.getFiles().filter((x) => x.name === f.name).length > 1;
		const s = same ? f.path : f.name;
		return omit && f.extension === "md" ? s.replace(/\.md$/, "") : s;
	}
	get resolvedLinks(): Record<string, Record<string, number>> {
		const out: Record<string, Record<string, number>> = {};
		for (const f of this.vault.getMarkdownFiles()) {
			const c = this.getFileCache(f)!;
			const to: Record<string, number> = (out[f.path] = {});
			for (const l of [...c.links, ...c.embeds, ...(c.frontmatterLinks ?? [])]) {
				const d = this.getFirstLinkpathDest(getLinkpath(l.link), f.path);
				if (d) to[d.path] = (to[d.path] ?? 0) + 1;
			}
		}
		return out;
	}
}

export class App {
	vault = new Vault();
	metadataCache = new MetadataCache(this.vault);
}
