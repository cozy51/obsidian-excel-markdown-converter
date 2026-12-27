/** Excelのシート名の規則（禁止文字・31文字・重複不可）に合わせて名前を整える。 */
export class SheetNamer {
	private readonly used = new Set<string>();
	readonly changed: { from: string; to: string }[] = [];

	name(raw: string): string {
		const base =
			raw
				// eslint-disable-next-line no-control-regex -- 制御文字を取り除くため
				.replace(/[\u0000-\u001f]/g, " ")
				.replace(/[\\/?*[\]:]/g, "_")
				.replace(/^'+|'+$/g, "")
				.trim() || "Sheet";
		let name = cut(/^history$/i.test(base) ? base + "_" : base, 31);
		for (let i = 2; this.used.has(name.toLowerCase()); i++) {
			const suffix = ` (${i})`;
			name = cut(base, 31 - suffix.length) + suffix;
		}
		this.used.add(name.toLowerCase());
		if (name !== raw) this.changed.push({ from: raw, to: name });
		return name;
	}
}

/** サロゲートペアを分断しないように切り詰める。 */
function cut(s: string, max: number): string {
	if (s.length <= max) return s;
	const t = s.slice(0, max);
	return (/[\uD800-\uDBFF]$/.test(t) ? t.slice(0, -1) : t).trimEnd();
}
