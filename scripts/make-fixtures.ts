/** tests/fixtures に、手動確認にも使えるテスト用Excelを書き出す。実在の業務データは含まない。 */
import { mkdirSync, writeFileSync } from "node:fs";
import { chartBook, gridBook, legacyBook, richBook, simpleBook } from "../tests/helpers/fixtures";

const dir = "tests/fixtures";
mkdirSync(dir, { recursive: true });
const files: [string, Uint8Array][] = [
	["基本.xlsx", await simpleBook()],
	["書式・数式・画像.xlsx", await richBook()],
	["複数の表.xlsx", await gridBook()],
	["グラフ・図形・マクロ.xlsm", await chartBook()],
	["旧形式.xls", legacyBook()],
	["先頭ゼロ.csv", new TextEncoder().encode("\uFEFF品番,名称,備考\r\n0012,ボルト,\"改行\nあり\"\r\n0013,ナット,=1+1\r\n")],
];
for (const [name, bytes] of files) {
	writeFileSync(`${dir}/${name}`, bytes);
	console.log(`${dir}/${name}`);
}
