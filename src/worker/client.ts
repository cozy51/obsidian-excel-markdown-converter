import type * as engine from "../core/engine";

export type EngineApi = typeof engine;
type Op = keyof EngineApi;

export class CancelledError extends Error {
	constructor() {
		super("変換をキャンセルしました。");
	}
}

/** 変換コアの呼び出し口。テストでは同じ形の直接呼び出しに差し替える。 */
export interface Engine {
	call<K extends Op>(op: K, args: Parameters<EngineApi[K]>, signal?: AbortSignal): Promise<Awaited<ReturnType<EngineApi[K]>>>;
	dispose(): void;
}

export class WorkerEngine implements Engine {
	private worker: Worker | null = null;
	private seq = 0;
	private readonly waiting = new Map<number, { resolve: (v: unknown) => void; reject: (e: Error) => void }>();

	constructor(private readonly source: string) {}

	private start(): Worker {
		if (this.worker) return this.worker;
		const url = URL.createObjectURL(new Blob([this.source], { type: "text/javascript" }));
		const w = new Worker(url);
		URL.revokeObjectURL(url);
		w.onmessage = (e: MessageEvent<{ id: number; result?: unknown; error?: string }>) => {
			const p = this.waiting.get(e.data.id);
			this.waiting.delete(e.data.id);
			if (e.data.error !== undefined) p?.reject(new Error(e.data.error));
			else p?.resolve(e.data.result);
		};
		w.onerror = (e) => this.stop(new Error(`変換処理が異常終了しました。${e.message ?? ""}`));
		return (this.worker = w);
	}

	private stop(reason: Error): void {
		this.worker?.terminate();
		this.worker = null;
		for (const p of this.waiting.values()) p.reject(reason);
		this.waiting.clear();
	}

	call<K extends Op>(op: K, args: Parameters<EngineApi[K]>, signal?: AbortSignal): Promise<Awaited<ReturnType<EngineApi[K]>>> {
		if (signal?.aborted) return Promise.reject(new CancelledError());
		return new Promise((resolve, reject) => {
			const id = ++this.seq;
			const abort = (): void => this.stop(new CancelledError());
			const done = <T>(fn: (v: T) => void) => (v: T): void => {
				signal?.removeEventListener("abort", abort);
				fn(v);
			};
			this.waiting.set(id, { resolve: done(resolve as (v: unknown) => void), reject: done(reject) });
			signal?.addEventListener("abort", abort, { once: true });
			this.start().postMessage({ id, op, args });
		});
	}

	dispose(): void {
		this.stop(new CancelledError());
	}
}
