import { rectRef } from "./a1";
import type { Cell, FidelityItem, SheetModel, WorkbookModel } from "./types";

class Tally {
	readonly items = new Map<string, FidelityItem>();
	check(label: string, ok: boolean, sample: () => string): void {
		let it = this.items.get(label);
		if (!it) this.items.set(label, (it = { label, total: 0, kept: 0, samples: [] }));
		it.total++;
		if (ok) it.kept++;
		else if (it.samples.length < 5) it.samples.push(sample());
	}
}

const same = (a: unknown, b: unknown): boolean => {
	if (a === b) return true;
	if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= Math.max(1e-9, Math.abs(a) * 1e-12);
	return JSON.stringify(sorted(a)) === JSON.stringify(sorted(b));
};
function sorted(v: unknown): unknown {
	if (Array.isArray(v)) return v.map(sorted);
	if (v === null || typeof v !== "object") return v;
	return Object.fromEntries(Object.entries(v).filter(([, x]) => x !== undefined && x !== null && x !== false && !(typeof x === "object" && Object.keys(x as object).length === 0)).sort(([a], [b]) => (a < b ? -1 : 1)).map(([k, x]) => [k, sorted(x)]));
}
const show = (x: Cell | undefined): string => JSON.stringify(x?.v ?? null).slice(0, 40);

/** 2つのブックを項目別に比較し、保持できた件数を数える。 */
export function compareWorkbooks(a: WorkbookModel, b: WorkbookModel, only?: string[]): FidelityItem[] {
	const t = new Tally();
	const list = a.sheets.filter((s) => !only || only.includes(s.name));
	const names = list.map((s) => s.name);
	const order = b.sheets.map((s) => s.name).filter((n) => names.includes(n));
	list.forEach((s, i) => {
		const o = b.sheets.find((x) => x.name === s.name);
		t.check("シート名・並び順", !!o && order[i] === s.name, () => s.name);
		if (o) compareSheet(s, o, a, b, t);
		else t.check("値", false, () => `シート「${s.name}」`);
	});
	return [...t.items.values()];
}

function compareSheet(s: SheetModel, o: SheetModel, a: WorkbookModel, b: WorkbookModel, t: Tally): void {
	if (s.state !== "visible") t.check("シートの表示状態", s.state === o.state, () => s.name);
	for (const [r, cells] of s.rows) {
		for (const [c, x] of cells) {
			const y = o.rows.get(r)?.get(c);
			const at = (): string => `${s.name}!${rectRef([r, c, r, c])}: ${show(x)} → ${show(y)}`;
			if (x.v !== null) {
				t.check(x.f ? "数式の計算結果" : { s: "文字列", n: "数値", d: "日付・時刻", b: "論理値", e: "エラー値", z: "文字列" }[x.t], !!y && x.t === y.t && same(x.v, y.v), at);
			}
			if (x.f) t.check("数式", x.f === y?.f && x.arr === y?.arr, () => `${s.name}!${rectRef([r, c, r, c])}: =${x.f} → ${y?.f ? "=" + y.f : "なし"}`);
			if (x.link && !x.f) t.check("ハイパーリンク", x.link === y?.link, at);
			if (x.note) t.check("コメント・メモ", x.note === y?.note, at);
			if (x.runs && x.runs.length > 1) t.check("セル内の部分書式", same(x.runs, y?.runs), at);
			if (x.s !== undefined) t.check("セルの書式", same(a.styles[x.s], y?.s === undefined ? undefined : b.styles[y.s]), () => `${s.name}!${rectRef([r, c, r, c])}`);
		}
	}
	const merges = new Set(o.merges.map(rectRef));
	for (const m of s.merges) t.check("セル結合", merges.has(rectRef(m)), () => `${s.name}!${rectRef(m)}`);
	for (const [c, d] of s.colDims) {
		if (d.w !== undefined) t.check("列幅", same(d.w, o.colDims.get(c)?.w), () => `${s.name} ${c}列目`);
		if (d.hidden) t.check("非表示の行・列", !!o.colDims.get(c)?.hidden, () => `${s.name} ${c}列目`);
	}
	for (const [r, d] of s.rowDims) {
		if (d.h !== undefined) t.check("行の高さ", same(d.h, o.rowDims.get(r)?.h), () => `${s.name} ${r}行目`);
		if (d.hidden) t.check("非表示の行・列", !!o.rowDims.get(r)?.hidden, () => `${s.name} ${r}行目`);
	}
	const left = [...o.images];
	for (const p of s.images) {
		const at = left.findIndex((q) => q.from.row === p.from.row && q.from.col === p.from.col && sameBytes(a.images[p.image]?.bytes, b.images[q.image]?.bytes));
		if (at >= 0) left.splice(at, 1);
		t.check("画像", at >= 0, () => `${s.name}!${rectRef([p.from.row + 1, p.from.col + 1, p.from.row + 1, p.from.col + 1])}`);
	}
	if (s.extras.views?.some((v) => (v as { state?: string }).state === "frozen")) t.check("ウィンドウ枠の固定", o.extras.views?.some((v) => (v as { state?: string }).state === "frozen") === true, () => s.name);
	if (s.extras.autoFilter) t.check("オートフィルター", s.extras.autoFilter === o.extras.autoFilter, () => s.name);
	for (const x of s.extras.tables ?? []) t.check("テーブル", same(x, o.extras.tables?.find((y) => y.name === x.name)), () => `${s.name}!${x.ref} ${x.name}`);
	for (const c of s.extras.conditional ?? []) t.check("条件付き書式", !!o.extras.conditional?.some((d) => d.ref === c.ref && d.rules.length === c.rules.length), () => `${s.name}!${c.ref}`);
	for (const k of Object.keys(s.extras.validations ?? {})) t.check("入力規則", !!o.extras.validations?.[k], () => `${s.name}!${k}`);
	for (const g of s.charts) t.check("グラフ", false, () => `${s.name}!${g.cell} ${g.type}`);
	for (const g of s.shapes) t.check("図形", false, () => `${s.name}!${g.cell} ${g.name}`);
}

function sameBytes(a: Uint8Array | undefined, b: Uint8Array | undefined): boolean {
	return !!a && !!b && a.length === b.length && a.every((x, i) => x === b[i]);
}
