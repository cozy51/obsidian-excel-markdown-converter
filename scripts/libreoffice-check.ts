/**
 * 往復変換で作成したExcelをLibreOfficeで開き、再保存したファイルと内容を比べる。
 * プラグイン以外のソフトでも壊れずに開けることの確認。LibreOffice（soffice）が必要。
 */
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { tablesToClipboard } from "../src/clipboard/to-excel";
import { readExcel } from "../src/core/read-excel";
import type { WorkbookModel } from "../src/core/types";
import { back, toMd } from "../tests/helpers/convert";
import { gridBook, richBook, simpleBook } from "../tests/helpers/fixtures";
import { tableBook } from "../tests/helpers/table-book";

const dir = mkdtempSync(join(tmpdir(), "excel-md-"));
// LibreOfficeは論理値を =TRUE() として保存し直すため、論理値は数式の有無を比べない
const values = (m: WorkbookModel): unknown => m.sheets.map((s) => [s.name, s.images.length, s.merges, [...s.rows].flatMap(([r, cells]) => [...cells].filter(([, x]) => x.v !== null && x.v !== "").map(([c, x]) => [r, c, x.t, x.v, x.t !== "b" && Boolean(x.f)]))]);
try {
	mkdirSync(join(dir, "out"));
	const books: [string, Uint8Array][] = [["simple", await simpleBook()], ["rich", await richBook()], ["grid", await gridBook()], ["table", await tableBook()]];
	for (const [name, bytes] of books) writeFileSync(join(dir, `${name}.xlsx`), (await back(await toMd(bytes))).out.bytes);
	execFileSync("soffice", [`-env:UserInstallation=file://${dir}/profile`, "--headless", "--convert-to", "xlsx", "--outdir", join(dir, "out"), ...books.map(([n]) => join(dir, `${n}.xlsx`))], { stdio: "pipe", timeout: 90000 });
	for (const [name] of books) {
		const read = async (p: string): Promise<WorkbookModel> => (await readExcel(new Uint8Array(readFileSync(p)), "xlsx", name)).model;
		assert.deepEqual(values(await read(join(dir, "out", `${name}.xlsx`))), values(await read(join(dir, `${name}.xlsx`))), name);
		console.log(`確認: ${name}.xlsx をLibreOfficeで開いて再保存しても、値・数式の有無・結合・画像数が一致`);
	}
	writeFileSync(join(dir, "clip.html"), tablesToClipboard([[["式", "番号", "数"], ["=1+1", "001", "12"], ["+SUM(1,2)", "1-2", "-5"]]], true).html);
	execFileSync("soffice", [`-env:UserInstallation=file://${dir}/profile`, "--headless", "--infilter=calc_HTML_WebQuery", "--convert-to", "xlsx", "--outdir", join(dir, "out"), join(dir, "clip.html")], { stdio: "pipe", timeout: 90000 });
	const clip = (await readExcel(new Uint8Array(readFileSync(join(dir, "out", "clip.xlsx"))), "xlsx", "clip")).model.sheets[0];
	const cells = [...clip.rows.values()].flatMap((r) => [...r.values()]);
	assert.deepEqual(cells.map((c) => c.v), ["式", "番号", "数", "'=1+1", "001", 12, "'+SUM(1,2)", "1-2", -5]);
	assert.ok(cells.every((c) => !c.f));
	console.log("確認: Excel用にコピーしたHTMLをLibreOfficeで読んでも、数式が実行されず、先頭のゼロが残る");
} finally {
	rmSync(dir, { recursive: true, force: true });
}
