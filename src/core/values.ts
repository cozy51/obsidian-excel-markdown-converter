import { SSF } from "@e965/xlsx";
import type { Cell, CellType } from "./types";

const DAY = 86400000;
const EPOCH = 25569;
const ssf = SSF as { is_date(fmt: string): boolean; format(fmt: string, v: number): string };

export function dateToSerial(d: Date): number {
	return d.getTime() / DAY + EPOCH;
}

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

/** 標準書式の数値。Excelの有効桁数(15桁)に合わせ、浮動小数の誤差を表に出さない。 */
export function plainNumber(v: number): string {
	if (Number.isInteger(v) && Math.abs(v) < 1e21) return String(v);
	return String(Number(v.toPrecision(15)));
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

export interface Inferred {
	t: CellType;
	v: string | number | boolean;
	fmt?: string;
}

function ymd(y: number, m: number, d: number): number | null {
	if (y < 1900 || y > 9999) return null;
	const date = new Date(Date.UTC(y, m - 1, d));
	if (date.getUTCMonth() !== m - 1 || date.getUTCDate() !== d) return null;
	const serial = dateToSerial(date);
	return serial < 61 ? null : serial;
}

function decimals(s: string): string {
	const n = s.includes(".") ? s.length - s.indexOf(".") - 1 : 0;
	return n ? "." + "0".repeat(n) : "";
}

/**
 * 文字列から値の型を推定する。元の表記を再現できない場合（先頭ゼロ・16桁以上など）は
 * 必ず文字列のまま返し、品番や長い番号を壊さない。数式には決して変換しない。
 */
export function inferValue(raw: string): Inferred {
	const s = raw.trim();
	const str: Inferred = { t: "s", v: raw };
	if (!s) return str;
	if (s === "TRUE" || s === "FALSE") return { t: "b", v: s === "TRUE" };
	if (/^#(N\/A|REF!|DIV\/0!|VALUE!|NAME\?|NUM!|NULL!)$/.test(s)) return { t: "e", v: s };
	let m = /^-?(0|[1-9]\d*)(\.\d+)?$/.exec(s);
	if (m) {
		if (s.replace(/[-.]/g, "").replace(/^0+/, "").length > 15) return str;
		const v = Number(s);
		if (Object.is(v, -0)) return str;
		return plainNumber(v) === s ? { t: "n", v } : { t: "n", v, fmt: "0" + decimals(s) };
	}
	m = /^(-?)([¥￥$€£]?)(\d{1,3}(?:,\d{3})+|\d{1,15})(\.\d+)?(%?)$/.exec(s);
	if (m && (m[2] || m[3].includes(",") || m[5]) && !(m[2] && m[5]) && !/^0\d/.test(m[3])) {
		const digits = m[3].replace(/,/g, "") + (m[4] ?? "");
		if (digits.replace(".", "").length > 15) return str;
		const v = Number(m[1] + digits);
		const int = m[3].includes(",") || m[2] ? "#,##0" : "0";
		if (m[5]) return { t: "n", v: Number((v / 100).toPrecision(15)), fmt: int + decimals(digits) + "%" };
		return { t: "n", v, fmt: (m[2] ? `"${m[2]}"` : "") + int + decimals(digits) };
	}
	m = /^(\d{4})([-/])(\d{1,2})\2(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s);
	if (m) {
		const day = ymd(Number(m[1]), Number(m[3]), Number(m[4]));
		if (day === null) return str;
		const padded = m[3].length === 2 && m[4].length === 2;
		const base = padded ? `yyyy${m[2]}mm${m[2]}dd` : `yyyy${m[2]}m${m[2]}d`;
		if (m[5] === undefined) return { t: "d", v: day, fmt: base };
		const time = clock(m[5], m[6], m[7]);
		if (time === null) return str;
		return { t: "d", v: day + time, fmt: `${base} hh:mm${m[7] ? ":ss" : ""}` };
	}
	m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s);
	if (m) {
		const time = clock(m[1], m[2], m[3]);
		if (time !== null) return { t: "d", v: time, fmt: `${m[1].length === 2 ? "hh" : "h"}:mm${m[3] ? ":ss" : ""}` };
	}
	return str;
}

function clock(h: string, m: string, s: string | undefined): number | null {
	const [hh, mm, ss] = [Number(h), Number(m), Number(s ?? 0)];
	return hh > 23 || mm > 59 || ss > 59 ? null : (hh * 3600 + mm * 60 + ss) / 86400;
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
