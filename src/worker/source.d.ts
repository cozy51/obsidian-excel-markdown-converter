/** esbuildがworker.tsをバンドルし、その内容を文字列として埋め込む（esbuild.config.mjs参照） */
declare module "worker:engine" {
	const source: string;
	export default source;
}
