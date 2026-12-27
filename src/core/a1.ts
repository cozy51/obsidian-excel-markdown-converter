import type { Rect } from "./types";

export const MAX_ROW = 1048576;
export const MAX_COL = 16384;

export function colName(n: number): string {
	let s = "";
	while (n > 0) {
		const m = (n - 1) % 26;
		s = String.fromCharCode(65 + m) + s;
		n = Math.floor((n - 1) / 26);
	}
	return s;
}

export function colNumber(s: string): number {
	let n = 0;
	for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
	return n;
}

export function addr(r: number, c: number): string {
	return colName(c) + String(r);
}

export function parseAddr(a: string): [r: number, c: number] | null {
	const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a.trim());
	return m ? [Number(m[2]), colNumber(m[1])] : null;
}

export function parseRect(ref: string): Rect | null {
	const [a, b] = ref.split(":");
	const p = parseAddr(a);
	const q = b === undefined ? p : parseAddr(b);
	if (!p || !q) return null;
	return [Math.min(p[0], q[0]), Math.min(p[1], q[1]), Math.max(p[0], q[0]), Math.max(p[1], q[1])];
}

export function rectRef([r1, c1, r2, c2]: Rect): string {
	return r1 === r2 && c1 === c2 ? addr(r1, c1) : `${addr(r1, c1)}:${addr(r2, c2)}`;
}
