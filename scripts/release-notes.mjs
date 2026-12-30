import { readFileSync } from "node:fs";

/** CHANGELOG.md から、指定したバージョンの変更内容だけを取り出す。 */
const version = process.argv[2];
const sections = readFileSync("CHANGELOG.md", "utf8").split(/^## /m).slice(1);
const section = sections.find((s) => s.split(/\r?\n/, 1)[0].trim() === version);
if (!section) {
	console.error(`CHANGELOG.md に「## ${version}」の見出しがありません。`);
	process.exit(1);
}
console.log(section.slice(section.indexOf("\n")).trim());
