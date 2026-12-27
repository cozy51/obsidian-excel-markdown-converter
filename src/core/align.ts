export interface Alignment {
	/** 新しい行・列の添字 → 元の添字（対応なしは -1） */
	rows: number[];
	cols: number[];
	/** 対応を特定できず、新規として扱った行の数 */
	uncertain: number;
	/** 行の並び順が変わったか */
	reordered: boolean;
	identical: boolean;
}

const identity = (n: number): number[] => Array.from({ length: n }, (_, i) => i);

/**
 * 元の表と編集後の表の行・列を対応付ける。どちらもセルのハッシュの行列で渡す。
 * 内容が一致する行を先に固定し、残りは前後関係と類似度で照合する。確信が持てない行は
 * 対応なしとして返し、古い書式や数式を別のセルに適用しない。
 */
export function alignTables(old: string[][], cur: string[][], blank: string): Alignment {
	const [n, m] = [old.length, cur.length];
	const [ow, cw] = [old[0]?.length ?? 0, cur[0]?.length ?? 0];
	if (n === m && ow === cw && old.every((r, i) => r.every((h, j) => h === cur[i][j]))) {
		return { rows: identity(m), cols: identity(cw), uncertain: 0, reordered: false, identical: true };
	}
	const cols = alignCols(old, cur, blank);
	const shared = identity(cw).filter((j) => cols[j] >= 0);
	const oldKeep = shared.map((j) => cols[j]);
	const oldKey = old.map((r) => oldKeep.map((j) => r[j]).join(" "));
	const curKey = cur.map((r) => shared.map((j) => r[j]).join(" "));

	const rows = new Array<number>(m).fill(-1);
	const taken = new Array<boolean>(n).fill(false);
	const pair = (i: number, o: number): void => {
		rows[i] = o;
		taken[o] = true;
	};
	// 見出し行はMarkdownの表では常に先頭にある
	if (n && m && (curKey[0] === oldKey[0] || similarity(old[0], cur[0], cols, blank) > 0 || n === m)) pair(0, 0);
	let head = 1;
	while (head < n && head < m && curKey[head] === oldKey[head]) pair(head, head++);
	let tail = 0;
	while (n - 1 - tail >= head && m - 1 - tail >= head && curKey[m - 1 - tail] === oldKey[n - 1 - tail]) {
		pair(m - 1 - tail, n - 1 - tail);
		tail++;
	}
	const byKey = new Map<string, number[]>();
	for (let o = head; o < n - tail; o++) if (!taken[o]) byKey.set(oldKey[o], [...(byKey.get(oldKey[o]) ?? []), o]);
	let last = head - 1;
	for (let i = head; i < m - tail; i++) {
		const list = byKey.get(curKey[i]);
		if (!list?.length) continue;
		const at = Math.max(0, list.findIndex((o) => o > last));
		const [o] = list.splice(at, 1);
		pair(i, o);
		last = o;
	}

	// 残った行を、直前・直後の対応済み行に挟まれた範囲内で照合する
	let uncertain = 0;
	for (let i = 1; i < m; i++) {
		if (rows[i] >= 0) continue;
		let end = i;
		while (end + 1 < m && rows[end + 1] < 0) end++;
		const lo = rows[i - 1] ?? -1;
		const hi = end + 1 < m ? rows[end + 1] : n;
		const free: number[] = [];
		for (let o = lo + 1; o < (hi > lo ? hi : n) && free.length < 400; o++) if (!taken[o]) free.push(o);
		const count = end - i + 1;
		const inPlace = free.length === count && hi > lo;
		for (let k = i; k <= end; k++) {
			const pos = inPlace ? free[k - i] : -1;
			// 行数が変わっていない範囲では、同じ位置の行が編集されたとみなす
			if (pos >= 0 && !taken[pos] && (n === m || similarity(old[pos], cur[k], cols, blank) > 0)) {
				pair(k, pos);
				continue;
			}
			let best = -1;
			let score = 0;
			let tie = false;
			for (const o of free) {
				if (taken[o]) continue;
				const s = similarity(old[o], cur[k], cols, blank);
				if (s > score) [best, score, tie] = [o, s, false];
				else if (s === score && s > 0) tie = true;
			}
			if (best >= 0 && score >= 0.5 && !tie) pair(k, best);
			else if (score > 0) uncertain++;
		}
		i = end;
	}
	let reordered = false;
	let max = -1;
	for (const o of rows) {
		if (o < 0) continue;
		if (o < max) reordered = true;
		max = Math.max(max, o);
	}
	return { rows, cols, uncertain, reordered, identical: false };
}

/** 空欄同士の一致は根拠にせず、値の入ったセルの一致率を返す。 */
function similarity(o: string[], c: string[], cols: number[], blank: string): number {
	let same = 0;
	let filled = 0;
	for (let j = 0; j < c.length; j++) {
		const a = cols[j] >= 0 ? o[cols[j]] : blank;
		if (a === blank && c[j] === blank) continue;
		filled++;
		if (a === c[j]) same++;
	}
	return filled ? same / filled : 0;
}

function alignCols(old: string[][], cur: string[][], blank: string): number[] {
	const [ow, cw] = [old[0]?.length ?? 0, cur[0]?.length ?? 0];
	const cols = new Array<number>(cw).fill(-1);
	const used = new Set<number>();
	if (!old.length || !cur.length) return cols;
	if (ow === cw && old[0].every((h, j) => h === cur[0][j])) return identity(cw);
	const bag = (rows: string[][], j: number): Map<string, number> => {
		const m = new Map<string, number>();
		for (const r of rows.slice(1)) if (r[j] !== blank) m.set(r[j], (m.get(r[j]) ?? 0) + 1);
		return m;
	};
	const oldBags = identity(ow).map((j) => bag(old, j));
	const curBags = identity(cw).map((j) => bag(cur, j));
	const pairs: { o: number; c: number; s: number }[] = [];
	for (let c = 0; c < cw; c++) {
		for (let o = 0; o < ow; o++) {
			let hit = 0;
			let total = 0;
			for (const [h, k] of curBags[c]) {
				total += k;
				hit += Math.min(k, oldBags[o].get(h) ?? 0);
			}
			const head = old[0][o] === cur[0][c] ? (old[0][o] === blank ? 0.2 : 1) : 0;
			const s = head + (total ? hit / total : 0);
			// 見出しも内容も空の列は、列数が同じ場合に限り位置で対応付ける
			const empty = total === 0 && oldBags[o].size === 0 && head > 0;
			if (s >= 0.6 || (empty && (ow === cw ? o === c : true))) pairs.push({ o, c, s: s - Math.abs(o - c) * 1e-4 });
		}
	}
	pairs.sort((a, b) => b.s - a.s);
	for (const p of pairs) {
		if (cols[p.c] >= 0 || used.has(p.o)) continue;
		cols[p.c] = p.o;
		used.add(p.o);
	}
	if (ow === cw) for (let c = 0; c < cw; c++) if (cols[c] < 0 && !used.has(c)) cols[c] = c;
	return cols;
}
