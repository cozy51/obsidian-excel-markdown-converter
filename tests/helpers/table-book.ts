import ExcelJS from "exceljs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

/** B2から始まる、計算列と集計行のあるテーブル。計算列の定義はExcelJSで書けないため後から加える。 */
export async function tableBook(xml: (s: string) => string = (s) => s, totals = true): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const s = wb.addWorksheet("売上");
	s.addTable({
		name: "売上表", ref: "B2", headerRow: true, totalsRow: totals, style: { theme: "TableStyleLight15", showRowStripes: true },
		columns: [{ name: "品名", totalsRowLabel: "集計", filterButton: true }, { name: "数量", totalsRowFunction: "sum", filterButton: true }, { name: "二倍", filterButton: true }],
		rows: [["ボルト", 1, null], ["ナット", 2, null], ["座金", 3, null]],
	});
	for (const r of [3, 4, 5]) s.getCell(r, 4).value = { formula: "売上表[[#This Row],[数量]]*2", result: (r - 2) * 2 };
	if (totals) s.getCell("C6").value = { formula: "SUBTOTAL(109,売上表[数量])", result: 6 };
	const zip = unzipSync(new Uint8Array(await wb.xlsx.writeBuffer()));
	const path = "xl/tables/table1.xml";
	zip[path] = strToU8(xml(strFromU8(zip[path]).replace(/(<tableColumn [^>]*name="二倍"[^>]*)\/>/, "$1><calculatedColumnFormula>売上表[[#This Row],[数量]]*2</calculatedColumnFormula></tableColumn>")));
	zip["xl/theme/theme1.xml"] = strToU8(strFromU8(zip["xl/theme/theme1.xml"]).replaceAll("ＭＳ Ｐゴシック", "游ゴシック"));
	return zipSync(zip);
}
