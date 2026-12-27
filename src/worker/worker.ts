import * as engine from "../core/engine";

/** 変換コアをWeb Worker内で実行し、変換中もObsidianの画面が固まらないようにする。 */
type Op = keyof typeof engine;

self.onmessage = async (e: MessageEvent<{ id: number; op: Op; args: unknown[] }>) => {
	const { id, op, args } = e.data;
	try {
		const fn = engine[op] as (...a: unknown[]) => unknown;
		self.postMessage({ id, result: await fn(...args) });
	} catch (err) {
		self.postMessage({ id, error: err instanceof Error ? err.message : String(err) });
	}
};
