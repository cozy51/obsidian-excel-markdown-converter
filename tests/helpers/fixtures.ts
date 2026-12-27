/** テスト用ファイルの生成。実在の業務データは使わず、必要な条件だけを再現する。 */
import * as XLSX from "@e965/xlsx";
import ExcelJS from "exceljs";
import { unzipSync, zipSync, zlibSync } from "fflate";

function crc32(b: Uint8Array): number {
	let c = ~0;
	for (const x of b) {
		c ^= x;
		for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (c & 1 ? 0xedb88320 : 0);
	}
	return ~c >>> 0;
}

/** 単色のPNG画像を作る。 */
export function png(width: number, height: number, rgb: [number, number, number]): Uint8Array {
	const raw = new Uint8Array(height * (1 + width * 3));
	for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) raw.set(rgb, y * (1 + width * 3) + 1 + x * 3);
	const chunk = (type: string, data: Uint8Array): Uint8Array => {
		const out = new Uint8Array(12 + data.length);
		const v = new DataView(out.buffer);
		v.setUint32(0, data.length);
		out.set(new TextEncoder().encode(type), 4);
		out.set(data, 8);
		v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
		return out;
	};
	const head = new Uint8Array(13);
	const v = new DataView(head.buffer);
	v.setUint32(0, width);
	v.setUint32(4, height);
	head.set([8, 2, 0, 0, 0], 8);
	const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", head), chunk("IDAT", zlibSync(raw)), chunk("IEND", new Uint8Array())];
	const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
	let at = 0;
	for (const p of parts) {
		out.set(p, at);
		at += p.length;
	}
	return out;
}

export const RED = png(120, 60, [220, 40, 40]);
export const BLUE = png(80, 80, [40, 80, 220]);

const bytes = async (wb: ExcelJS.Workbook): Promise<Uint8Array> => new Uint8Array(await wb.xlsx.writeBuffer());

/** 依頼書の例と同じ構成のブック */
export async function simpleBook(): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const a = wb.addWorksheet("部品一覧");
	a.addRows([["品番", "名称", "数量"], ["A001", "ボルト", 4], ["A002", "ナット", 8]]);
	const b = wb.addWorksheet("改訂履歴");
	b.addRows([["日付", "改訂内容"], [new Date(Date.UTC(2026, 11, 27)), "新規作成"]]);
	b.getCell("A2").numFmt = "yyyy/m/d";
	return bytes(wb);
}

/** 保持すべき情報をひととおり含むブック */
export async function richBook(): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const ws = wb.addWorksheet("部品一覧", { views: [{ state: "frozen", xSplit: 0, ySplit: 4 }], properties: { tabColor: { argb: "FFFF0000" } } });
	const thin = { style: "thin" as const, color: { argb: "FF000000" } };
	ws.getCell("B2").value = "部品管理表（2026年度）";
	ws.getCell("B2").font = { bold: true, size: 16, color: { argb: "FF1F4E79" } };
	ws.mergeCells("B2:H2");
	const header = ["品番", "名称", "数量", "単価", "金額", "納期", "備考"];
	header.forEach((h, i) => {
		const c = ws.getCell(4, i + 2);
		c.value = h;
		c.font = { bold: true };
		c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
		c.border = { top: thin, left: thin, bottom: thin, right: thin };
	});
	const rows: [string, string, number, number, Date | null, unknown][] = [
		["0012345", "ボルト M6×20", 4, 120, new Date(Date.UTC(2026, 11, 27)), "1行目\n2行目"],
		["0012346", "ナット | M6", 8, 35, new Date(Date.UTC(2027, 0, 15)), "*重要* #注意 <b>タグ</b> $5 と $6"],
		["12345678901234567890", "座金", 16, 5, null, { richText: [{ text: "通常" }, { text: "強調", font: { bold: true, color: { argb: "FFFF0000" } } }] }],
		["A-004", "スペーサー", 2, 1500, new Date(Date.UTC(2027, 1, 1, 13, 30)), { text: "カタログ", hyperlink: "https://example.com/a(b).html?x=1&y=2", tooltip: "説明" }],
	];
	rows.forEach(([no, name, qty, price, due, note], i) => {
		const r = 5 + i;
		ws.getCell(r, 2).value = no;
		ws.getCell(r, 3).value = name;
		ws.getCell(r, 4).value = qty;
		ws.getCell(r, 5).value = price;
		ws.getCell(r, 5).numFmt = "#,##0";
		ws.getCell(r, 6).value = { formula: `D${r}*E${r}`, result: qty * price };
		ws.getCell(r, 6).numFmt = "#,##0";
		if (due) ws.getCell(r, 7).value = due;
		ws.getCell(r, 7).numFmt = i === 3 ? "yyyy/mm/dd hh:mm" : "yyyy/mm/dd";
		ws.getCell(r, 8).value = note as ExcelJS.CellValue;
	});
	ws.getCell("B9").value = "合計";
	ws.mergeCells("B9:C9");
	ws.getCell("D9").value = { formula: "SUM(D5:D8)", result: 30 };
	ws.getCell("F9").value = { formula: "SUM(F5:F8)", result: 480 + 280 + 80 + 3000 };
	ws.getCell("F9").numFmt = "#,##0";
	ws.getCell("F9").font = { bold: true };
	ws.getCell("H9").value = { formula: `IF(F9>1000,"高額","少額")`, result: "高額" };
	ws.getCell("B5").note = "在庫を確認すること";
	ws.getCell("C6").font = { italic: true, underline: true };
	ws.getRow(7).hidden = true;
	ws.getRow(5).height = 40;
	ws.getColumn(3).width = 24;
	ws.getColumn(5).hidden = true;
	ws.autoFilter = "B4:H8";
	ws.addConditionalFormatting({ ref: "D5:D8", rules: [{ type: "cellIs", operator: "greaterThan", formulae: ["10"], priority: 1, style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } } } }] });
	for (const r of [5, 6, 7, 8]) ws.getCell(r, 4).dataValidation = { type: "whole", operator: "between", formulae: [0, 100], allowBlank: true };
	const red = wb.addImage({ buffer: RED as unknown as ExcelJS.Buffer, extension: "png" });
	const blue = wb.addImage({ buffer: BLUE as unknown as ExcelJS.Buffer, extension: "png" });
	ws.addImage(red, { tl: { col: 1, row: 10 }, ext: { width: 120, height: 60 } });
	ws.addImage(blue, { tl: { col: 4, row: 10 }, ext: { width: 80, height: 80 } });

	const sum = wb.addWorksheet("集計 2026");
	sum.addRows([["項目", "値"], ["総額", null], ["割合", 0.125], ["有効", true], ["エラー", null], ["時刻", 0.5625]]);
	sum.getCell("B2").value = { formula: "部品一覧!F9", result: 3840 };
	sum.getCell("B3").numFmt = "0.0%";
	sum.getCell("B5").value = { formula: "1/0", result: { error: "#DIV/0!" } as ExcelJS.CellErrorValue };
	sum.getCell("B6").numFmt = "h:mm";
	sum.getCell("D1").value = "右側の表";
	sum.getCell("D2").value = 3.14159265;
	sum.getCell("D2").numFmt = "0.00";
	sum.getCell("A10").value = "2つ目の表";
	sum.getCell("A11").value = "区分";
	sum.getCell("B11").value = "件数";
	sum.getCell("A12").value = "甲";
	sum.getCell("B12").value = 3;

	wb.addWorksheet("空白");
	const hidden = wb.addWorksheet("非表示マスタ", { state: "hidden" });
	hidden.addRows([["コード", "名称"], ["01", "鋼"], ["02", "樹脂"]]);
	wb.definedNames.add("部品一覧!$F$9", "総額");
	return bytes(wb);
}

/** 方眼紙のように結合を多用した帳票 */
export async function gridBook(): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const ws = wb.addWorksheet("帳票");
	const put = (range: string, v: ExcelJS.CellValue): void => {
		ws.getCell(range.split(":")[0]).value = v;
		ws.mergeCells(range);
	};
	put("A1:F1", "申請書");
	put("A3:B4", "氏名");
	put("C3:F4", "山田 太郎");
	put("A5:B5", "部署");
	put("C5:F5", "設計課");
	put("A6:B7", "理由");
	put("C6:F7", "出張のため");
	return bytes(wb);
}

/** グラフ・図形・マクロを含むブック（ExcelJSでは作れない部品をXMLで追加する） */
export async function chartBook(): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const ws = wb.addWorksheet("売上");
	ws.addRows([["月", "売上"], ["1月", 10], ["2月", 20]]);
	ws.addImage(wb.addImage({ buffer: RED as unknown as ExcelJS.Buffer, extension: "png" }), { tl: { col: 5, row: 1 }, ext: { width: 60, height: 30 } });
	const files = unzipSync(await bytes(wb));
	const enc = new TextEncoder();
	const dec = new TextDecoder();
	const drawing = "xl/drawings/drawing1.xml";
	const anchor = (row: number, body: string): string =>
		`<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + 5}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${body}<xdr:clientData/></xdr:twoCellAnchor>`;
	const chartFrame = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="グラフ 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId99"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
	const shape = `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="10" name="テキスト ボックス 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>注記: 税抜&amp;概算</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
	files[drawing] = enc.encode(dec.decode(files[drawing]).replace("</xdr:wsDr>", anchor(5, chartFrame) + anchor(12, shape) + "</xdr:wsDr>"));
	const rel = "xl/drawings/_rels/drawing1.xml.rels";
	files[rel] = enc.encode(dec.decode(files[rel]).replace("</Relationships>", `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`));
	files["xl/charts/chart1.xml"] = enc.encode(
		`<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>売上推移</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>売上!$B$1</c:f><c:strCache><c:pt idx="0"><c:v>売上</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:f>売上!$B$2:$B$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
	);
	files["xl/vbaProject.bin"] = enc.encode("dummy");
	return zipSync(files);
}

export function legacyBook(): Uint8Array {
	const wb = XLSX.utils.book_new();
	const ws = XLSX.utils.aoa_to_sheet([["品番", "数量", "合計"], ["001", 4, null], ["002", 6, null]]);
	ws.C2 = { t: "n", v: 10, f: "SUM(B2:B3)" };
	ws["!merges"] = [{ s: { r: 1, c: 2 }, e: { r: 2, c: 2 } }];
	XLSX.utils.book_append_sheet(wb, ws, "旧形式");
	return new Uint8Array(XLSX.write(wb, { type: "array", bookType: "biff8" }) as ArrayBuffer);
}

export async function largeBook(rows: number, cols = 10): Promise<Uint8Array> {
	const wb = new ExcelJS.Workbook();
	const ws = wb.addWorksheet("大量データ");
	ws.addRow(Array.from({ length: cols }, (_, i) => `列${i + 1}`));
	for (let r = 1; r <= rows; r++) ws.addRow(Array.from({ length: cols }, (_, i) => (i === 0 ? `P${String(r).padStart(7, "0")}` : i % 3 ? r * i : `項目 ${r}-${i}`)));
	return bytes(wb);
}
