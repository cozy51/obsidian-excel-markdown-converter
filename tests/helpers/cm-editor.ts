/** Obsidianのエディタと同じCodeMirror 6で、Editor APIのうち使用する部分を再現する。履歴（元に戻す）も実物を使う。 */
import { history, undo } from "@codemirror/commands";
import { type Extension, EditorState } from "@codemirror/state";
import { EditorView } from "@codemirror/view";

interface Pos {
	line: number;
	ch: number;
}

export class CmEditor {
	readonly cm: EditorView;

	/** text の「‸」はカーソル、「«」「»」は選択範囲を表す。 */
	constructor(text: string, extensions: Extension = []) {
		const start = text.search(/[‸«]/);
		const doc = text.replace(/[‸«»]/g, "");
		const end = text.includes("»") ? text.indexOf("»") - 1 : start;
		this.cm = new EditorView({
			state: EditorState.create({ doc, selection: { anchor: Math.max(start, 0), head: Math.max(end, 0) }, extensions: [history(), EditorState.allowMultipleSelections.of(true), extensions] }),
			parent: document.body,
		});
	}
	posToOffset(p: Pos): number {
		const line = this.cm.state.doc.line(p.line + 1);
		return Math.min(line.from + p.ch, line.to);
	}
	offsetToPos(o: number): Pos {
		const line = this.cm.state.doc.lineAt(o);
		return { line: line.number - 1, ch: o - line.from };
	}
	getValue(): string {
		return this.cm.state.doc.toString();
	}
	getLine(n: number): string {
		return this.cm.state.doc.line(n + 1).text;
	}
	lastLine(): number {
		return this.cm.state.doc.lines - 1;
	}
	getCursor(side: "from" | "to" | "head" | "anchor" = "head"): Pos {
		return this.offsetToPos(this.cm.state.selection.main[side]);
	}
	setCursor(p: Pos): void {
		this.cm.dispatch({ selection: { anchor: this.posToOffset(p) } });
	}
	listSelections(): { anchor: Pos; head: Pos }[] {
		return this.cm.state.selection.ranges.map((r) => ({ anchor: this.offsetToPos(r.anchor), head: this.offsetToPos(r.head) }));
	}
	replaceRange(text: string, from: Pos, to: Pos = from, origin?: string): void {
		this.cm.dispatch({ changes: { from: this.posToOffset(from), to: this.posToOffset(to), insert: text }, userEvent: origin });
	}
	scrollIntoView(): void {}
	undo(): boolean {
		return undo(this.cm);
	}
	/** 本文に「‸」でカーソル位置を示した文字列 */
	marked(): string {
		const at = this.cm.state.selection.main.head;
		const t = this.getValue();
		return `${t.slice(0, at)}‸${t.slice(at)}`;
	}
}
