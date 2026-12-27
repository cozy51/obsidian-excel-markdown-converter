import esbuild from "esbuild";

const production = process.argv.includes("production");
const banner = `/*
Excel Markdown Converter (MIT License)
ソースコード: https://github.com/cozy51/obsidian-excel-markdown-converter
同梱ライブラリの著作権表示: 上記リポジトリの THIRD_PARTY_NOTICES.md
*/`;
const common = { bundle: true, minify: production, target: "es2022", legalComments: "none", logLevel: "info" };

/** Workerでは document を使えないため、依存ライブラリもWorker用の版（conditions: worker）を選ぶ。 */
/** 変換コア（ライブラリを含む）をWorker用に1ファイルへまとめ、文字列として main.js に埋め込む。 */
const inlineWorker = {
	name: "inline-worker",
	setup(build) {
		build.onResolve({ filter: /^worker:engine$/ }, () => ({ path: "engine", namespace: "worker" }));
		build.onLoad({ filter: /.*/, namespace: "worker" }, async () => {
			const r = await esbuild.build({ ...common, entryPoints: ["src/worker/worker.ts"], write: false, format: "iife", platform: "browser", conditions: ["worker"], metafile: true, define: { global: "self" } });
			return { contents: r.outputFiles[0].text, loader: "text", watchFiles: Object.keys(r.metafile.inputs) };
		});
	},
};

const ctx = await esbuild.context({
	...common,
	entryPoints: ["src/main.ts"],
	outfile: "main.js",
	format: "cjs",
	external: ["obsidian", "electron"],
	banner: { js: banner },
	charset: "utf8",
	sourcemap: production ? false : "inline",
	plugins: [inlineWorker],
});
if (production) {
	await ctx.rebuild();
	await ctx.dispose();
} else await ctx.watch();
