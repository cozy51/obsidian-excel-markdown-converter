/** クリップボードの読み書き。端末内のクリップボードだけを使い、外部とは通信しない。 */
import type { ClipboardContent } from "./to-markdown";

/** 貼り付けイベントを介さずに読み取る（メニューとコマンド用）。HTMLを読めない環境では文字だけを使う。 */
export async function readClipboard(): Promise<ClipboardContent> {
	const clipboard = navigator.clipboard as Clipboard & { read?(options?: { unsanitized: string[] }): Promise<ClipboardItems> };
	if (clipboard.read) {
		try {
			const out: ClipboardContent = { html: "", text: "" };
			for (const item of await clipboard.read({ unsanitized: ["text/html"] })) {
				if (!out.html && item.types.includes("text/html")) out.html = await (await item.getType("text/html")).text();
				if (!out.text && item.types.includes("text/plain")) out.text = await (await item.getType("text/plain")).text();
			}
			if (out.html || out.text) return out;
		} catch {
			// 形式を指定した読み取りに対応していない環境では、下の方法で文字だけを読み取る
		}
	}
	return { html: "", text: await clipboard.readText() };
}

/**
 * copy イベントで書き込む。Clipboard APIと違って、Excelに文字列だと伝える書式指定が取り除かれない。
 */
function writeByEvent(doc: Document, content: ClipboardContent): boolean {
	let done = false;
	const onCopy = (e: ClipboardEvent): void => {
		if (!e.clipboardData) return;
		e.preventDefault();
		e.stopImmediatePropagation();
		e.clipboardData.setData("text/plain", content.text);
		e.clipboardData.setData("text/html", content.html);
		done = true;
	};
	const target = doc.defaultView ?? doc;
	target.addEventListener("copy", onCopy as EventListener, true);
	try {
		// 非推奨の機能だが、書式指定を残したHTMLを書き込む方法がほかにない。使えない環境では下の方法に切り替わる
		(doc as { execCommand?(command: string): boolean }).execCommand?.("copy");
	} catch {
		done = false;
	} finally {
		target.removeEventListener("copy", onCopy as EventListener, true);
	}
	return done;
}

export async function writeClipboard(doc: Document, content: ClipboardContent): Promise<void> {
	if (writeByEvent(doc, content)) return;
	try {
		const blob = (type: string, s: string): Blob => new Blob([s], { type });
		await navigator.clipboard.write([new ClipboardItem({ "text/plain": blob("text/plain", content.text), "text/html": blob("text/html", content.html) })]);
	} catch {
		await navigator.clipboard.writeText(content.text);
	}
}
