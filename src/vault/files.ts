import { type App, TFile, TFolder, normalizePath } from "obsidian";

/** WindowsとmacOSの両方で使え、Obsidianのリンクにも使えるファイル名にする。 */
export function safeName(name: string): string {
	const s = name
		.normalize("NFC")
		// eslint-disable-next-line no-control-regex -- 制御文字を取り除くため
		.replace(/[\u0000-\u001f\\/:*?"<>|#^[\]]/g, "_")
		.replace(/\s+/g, " ")
		.replace(/^[. ]+|[. ]+$/g, "");
	const cut = [...(/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(s) ? s + "_" : s)].slice(0, 100).join("");
	return cut || "無題";
}

/** 設定で入力されたフォルダをVault内の相対パスに正規化する。Vaultの外を指す指定は拒否する。 */
export function safeFolder(input: string): string {
	const p = input.trim().replace(/\\/g, "/");
	if (!p || p === "/" || p === ".") return "";
	const parts = p.split("/").filter((x) => x && x !== ".");
	if (parts.includes("..") || /^[a-zA-Z]:/.test(p)) throw new Error(`フォルダの指定がVaultの外を指しています: ${input}`);
	return normalizePath(parts.join("/"));
}

export const join = (folder: string, name: string): string => (folder && folder !== "/" ? `${folder}/${name}` : name);

/** 大文字・小文字を区別しないOSでも衝突しないように、既存のファイルを探す。 */
export function findExisting(app: App, path: string): TFile | TFolder | null {
	const hit = app.vault.getAbstractFileByPath(path);
	if (hit instanceof TFile || hit instanceof TFolder) return hit;
	const at = path.lastIndexOf("/");
	const parent = app.vault.getAbstractFileByPath(at < 0 ? "/" : path.slice(0, at));
	if (!(parent instanceof TFolder)) return null;
	const lower = path.toLowerCase();
	const found = parent.children.find((c) => c.path.toLowerCase() === lower);
	return found instanceof TFile || found instanceof TFolder ? found : null;
}

export function uniquePath(app: App, folder: string, base: string, ext: string, reserved: Set<string> = new Set()): string {
	for (let i = 1; ; i++) {
		const path = normalizePath(join(folder, `${base}${i === 1 ? "" : `_${i}`}.${ext}`));
		if (!findExisting(app, path) && !reserved.has(path.toLowerCase())) return path;
	}
}

export function sameBytes(a: ArrayBuffer, b: Uint8Array): boolean {
	if (a.byteLength !== b.length) return false;
	const x = new Uint8Array(a);
	return x.every((v, i) => v === b[i]);
}

export const toBuffer = (b: Uint8Array): ArrayBuffer => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;

/** Vaultへの変更を記録し、途中で失敗したときに逆順で元へ戻す。 */
export class Transaction {
	private readonly undo: (() => Promise<void>)[] = [];
	readonly created: string[] = [];

	constructor(private readonly app: App) {}

	private async ensureFolder(path: string): Promise<void> {
		const at = path.lastIndexOf("/");
		if (at < 0) return;
		let cur = "";
		for (const part of path.slice(0, at).split("/")) {
			cur = join(cur, part);
			const hit = findExisting(this.app, cur);
			if (hit instanceof TFile) throw new Error(`フォルダを作成できません。同名のファイルがあります: ${cur}`);
			if (hit) continue;
			await this.app.vault.createFolder(cur);
			const folder = cur;
			this.undo.push(async () => {
				const f = this.app.vault.getAbstractFileByPath(folder);
				if (f instanceof TFolder && !f.children.length) await this.app.vault.delete(f);
			});
		}
	}

	async write(path: string, data: string | Uint8Array): Promise<TFile> {
		const vault = this.app.vault;
		const hit = findExisting(this.app, path);
		if (hit instanceof TFolder) throw new Error(`同名のフォルダがあるため保存できません: ${path}`);
		if (hit) {
			const before = await vault.readBinary(hit);
			this.undo.push(() => vault.modifyBinary(hit, before));
			if (typeof data === "string") await vault.modify(hit, data);
			else await vault.modifyBinary(hit, toBuffer(data));
			return hit;
		}
		await this.ensureFolder(path);
		const file = typeof data === "string" ? await vault.create(path, data) : await vault.createBinary(path, toBuffer(data));
		this.created.push(path);
		this.undo.push(() => vault.delete(file));
		return file;
	}

	/** 本文を書き換える。変換中に他の操作で編集されていた場合、取り消し時にその編集を消さない。 */
	async edit(file: TFile, fn: (text: string) => string): Promise<void> {
		let before = "";
		let after = "";
		await this.app.vault.process(file, (t) => {
			before = t;
			return (after = fn(t));
		});
		if (before === after) return;
		this.undo.push(async () => {
			await this.app.vault.process(file, (t) => (t === after ? before : t));
		});
	}

	async move(file: TFile, path: string): Promise<void> {
		await this.ensureFolder(path);
		const from = file.path;
		// fileManager.renameFile はリンクを移動先に書き換えてしまうため、vault.rename を使う
		await this.app.vault.rename(file, path);
		this.undo.push(() => this.app.vault.rename(file, from));
	}

	async rollback(): Promise<string[]> {
		const failed: string[] = [];
		for (const u of this.undo.reverse()) {
			try {
				await u();
			} catch (e) {
				failed.push(e instanceof Error ? e.message : String(e));
			}
		}
		this.undo.length = 0;
		return failed;
	}
}
