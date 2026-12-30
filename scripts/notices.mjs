/** main.js に含まれるライブラリの著作権表示をまとめる（使い方: npm run notices）。 */
import { existsSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import esbuild from "esbuild";

const r = await esbuild.build({ entryPoints: ["src/worker/worker.ts"], bundle: true, write: false, metafile: true, platform: "browser", conditions: ["worker"], define: { global: "self" }, logLevel: "error" });
const names = new Set(Object.keys(r.metafile.inputs).map((p) => /node_modules\/((?:@[^/]+\/)?[^/]+)\//.exec(p)?.[1]).filter(Boolean));
// exceljs.min.js の中にまとめられている依存ライブラリ
for (const n of ["jszip", "pako", "lie", "immediate", "setimmediate", "saxes", "xmlchars", "dayjs", "fast-csv", "@fast-csv/format", "@fast-csv/parse", "uuid", "readable-stream", "inherits", "string_decoder", "safe-buffer"]) names.add(n);

const out = ["# 同梱ライブラリの著作権表示", "", "`main.js` には、次のライブラリが含まれています。"];
for (const n of [...names].sort()) {
	const dir = `node_modules/${n}`;
	if (!existsSync(dir)) continue;
	const pkg = JSON.parse(readFileSync(`${dir}/package.json`, "utf8"));
	const file = readdirSync(dir).find((f) => /^licen[cs]e/i.test(f));
	out.push("", `## ${n} ${pkg.version}`, "", `ライセンス: ${typeof pkg.license === "string" ? pkg.license : (pkg.license?.type ?? "不明")}`);
	if (file) out.push("", "```text", readFileSync(`${dir}/${file}`, "utf8").replace(/\r/g, "").trim(), "```");
}
out.push(
	"", "## Excel to Markdown Table 0.4.0（機能の統合元）", "",
	"クリップボード変換は、https://github.com/ganesshkumar/obsidian-excel-to-markdown-table の機能を統合したものです。", "",
	"ライセンス: MIT", "", "```text", readFileSync("licenses/obsidian-excel-to-markdown-table.txt", "utf8").replace(/\r/g, "").trim(), "```",
);
writeFileSync("THIRD_PARTY_NOTICES.md", out.join("\n") + "\n");
