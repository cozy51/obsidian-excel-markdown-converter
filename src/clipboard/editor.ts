/** エディタへの表の挿入と、エディタからの表の取り出し。 */
import type { Editor, EditorPosition } from "obsidian";
import { type LineRange, isLiteralBlock, quotePrefix, tableAt, tableCells } from "../core/table-scan";

const linesOf = (editor: Editor): string[] => editor.getValue().split("\n");

/** 既存の表の途中かどうか。表の全体を選んでいる場合は、置き換えられるため含めない。 */
function splitsTable(lines: string[], from: EditorPosition, to: EditorPosition): boolean {
	const top = tableAt(lines, from.line);
	const bottom = tableAt(lines, to.line);
	const before = !top || (from.line === top.from && lines[from.line].slice(0, from.ch).trim() === "");
	const single = from.line === to.line && from.ch === to.ch;
	const after = !bottom || (to.line === bottom.from && to.ch === 0) || (to.line === bottom.to && lines[to.line].slice(to.ch).trim() === "");
	return !before || (!single && !after);
}

export type InsertPlace = "ok" | "table" | "literal";

/** 選択範囲（カーソル位置）に表を挿入できるかどうか。 */
export function insertPlace(editor: Editor): InsertPlace {
	const lines = linesOf(editor);
	const from = editor.getCursor("from");
	if (isLiteralBlock(lines, from.line)) return "literal";
	return splitsTable(lines, from, editor.getCursor("to")) ? "table" : "ok";
}

/**
 * 選択範囲を表で置き換え、次の行にカーソルを置く。表と認識されるように前後へ空行を補い、
 * 引用・コールアウトの中では行頭記号を続ける。変更は1回だけなので、一度の「元に戻す」で戻る。
 */
export function insertTable(editor: Editor, table: string[]): void {
	const from = editor.getCursor("from");
	const to = editor.getCursor("to");
	const first = editor.getLine(from.line);
	const matched = quotePrefix(first);
	const prefix = matched.length <= from.ch ? matched : "";
	const mark = prefix.trimEnd();
	const quote = mark && mark + " ";

	let head = "";
	if (first.slice(prefix.length, from.ch).trim()) head = `\n${mark}\n${quote}`;
	else {
		// 字下げが残ると、表ではなくコードブロックになることがある
		from.ch = prefix.length;
		const above = from.line > 0 ? editor.getLine(from.line - 1) : "";
		if (above.slice(quotePrefix(above).length).trim()) head = `\n${quote}`;
	}
	const rest = editor.getLine(to.line).slice(to.ch);
	const last = to.line >= editor.lastLine();
	const below = last ? "" : editor.getLine(to.line + 1);
	const follows = below.slice(quotePrefix(below).length).trim() !== "";
	const tail = rest.trim() ? `\n${mark}\n${quote}` : last || follows ? `\n${quote}` : "";
	const text = head + table.join("\n" + quote) + tail;
	if (!rest.trim()) to.ch += rest.length;
	editor.replaceRange(text, from, to, "input.paste");

	const added = text.split("\n");
	const line = from.line + added.length - 1;
	const end = tail ? { line, ch: (added.length > 1 ? 0 : from.ch) + added[added.length - 1].length } : { line: line + 1, ch: editor.getLine(line + 1).length };
	editor.setCursor(end);
	editor.scrollIntoView({ from: end, to: end });
}

/** ライブプレビューの表をセル内で編集しているときに、その表の行を調べる（公開APIでは分からない）。 */
function widgetLine(editor: Editor): number | null {
	const view = (editor as unknown as { cm?: { dom: HTMLElement; posAtDOM(n: Node): number } }).cm;
	const widget = view?.dom.ownerDocument.activeElement?.closest(TABLE_WIDGET);
	if (!view || !widget || !view.dom.contains(widget)) return null;
	try {
		return editor.offsetToPos(view.posAtDOM(widget)).line;
	} catch {
		return null;
	}
}

/** ライブプレビューの表の要素 */
export const TABLE_WIDGET = ".cm-table-widget";

/** コピーする行の範囲。複数行か、1行の全体を選んだときだけ選択範囲を使い、それ以外は表の全体にする。 */
function target(editor: Editor): { range: LineRange; whole: boolean } {
	const inWidget = widgetLine(editor);
	if (inWidget !== null) return { range: { from: inWidget, to: inWidget }, whole: true };
	const from = editor.getCursor("from");
	const to = editor.getCursor("to");
	const end = to.line > from.line && to.ch === 0 ? to.line - 1 : to.line;
	const partial = to.line === from.line && (from.ch > 0 || to.ch < editor.getLine(to.line).length);
	return { range: { from: from.line, to: end }, whole: partial || (from.line === to.line && from.ch === to.ch) };
}

/** 選択範囲かカーソル位置にある表を、エスケープを解除する前のセルで返す。 */
export function selectedTables(editor: Editor): string[][][] {
	const lines = linesOf(editor);
	const { range, whole } = target(editor);
	const out: string[][][] = [];
	for (let i = range.from; i <= range.to; i++) {
		const t = lines[i].includes("|") ? tableAt(lines, i) : null;
		if (!t) continue;
		if (!isLiteralBlock(lines, i)) {
			const cells = tableCells(lines, t, whole ? t : range);
			if (cells.length) out.push(cells);
		}
		i = t.to;
	}
	return out;
}
