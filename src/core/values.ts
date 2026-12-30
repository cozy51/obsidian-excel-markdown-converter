import { SSF } from "@e965/xlsx";
import { plainNumber } from "./infer";
import type { Cell, CellType } from "./types";

export { dateToSerial, plainNumber } from "./infer";

const ssf = SSF as { is_date(fmt: string): boolean; format(fmt: string, v: number): string };

export function isDateFormat(fmt: string | undefined): boolean {
	return !!fmt && fmt !== "General" && fmt !== "@" && ssf.is_date(fmt);
}

function tryFormat(fmt: string, v: number): string {
	try {
		return ssf.format(fmt, v);
	} catch {
		return "";
	}
}

export function isoDate(v: number, fmt?: string): string {
	if (fmt && /\[[hms]+\]/i.test(fmt)) return tryFormat("[h]:mm:ss", v);
	const hasSec = Math.round(v * 86400) % 60 !== 0;
	const time = hasSec ? "hh:mm:ss" : "hh:mm";
	if (v >= 0 && v < 1) return tryFormat(time, v);
	const frac = Math.round((v - Math.floor(v)) * 86400);
	return tryFormat(frac === 0 || frac === 86400 ? "yyyy-mm-dd" : `yyyy-mm-dd ${time}`, v);
}

/** 書式を適用した表示用文字列を作る。 */
export function displayText(t: CellType, v: Cell["v"], fmt: string | undefined, dateStyle: "iso" | "excel"): string {
	if (v === null) return "";
	switch (t) {
		case "b":
			return v ? "TRUE" : "FALSE";
		case "n":
			if (typeof v !== "number") return String(v);
			if (!fmt || fmt === "General" || fmt === "@") return plainNumber(v);
			return tryFormat(fmt, v).trim() || plainNumber(v);
		case "d":
			if (typeof v !== "number") return String(v);
			return (dateStyle === "excel" && fmt ? tryFormat(fmt, v).trim() : "") || isoDate(v, fmt) || plainNumber(v);
		default:
			return String(v);
	}
}

/** 差分照合用の短いハッシュ（FNV-1a）。 */
export function hash(s: string): string {
	let h = 0x811c9dc5;
	for (let i = 0; i < s.length; i++) {
		h ^= s.charCodeAt(i);
		h = Math.imul(h, 0x01000193);
	}
	return (h >>> 0).toString(36);
}
