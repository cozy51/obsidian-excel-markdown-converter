/**
 * 表計算ソフトがクリップボードに入れる内容の見本。ExcelとGoogle スプレッドシートは、公開されている出力形式に
 * 合わせて手で作ったもので、実際のソフトからコピーしたものではない。
 */
export interface Clip {
	html: string;
	text: string;
}

/** Excel（Windows版）。cells は <tr> の並び */
export function excelHtml(cells: string): string {
	return `<html xmlns:v="urn:schemas-microsoft-com:vml"\r\nxmlns:o="urn:schemas-microsoft-com:office:office"\r\nxmlns:x="urn:schemas-microsoft-com:office:excel"\r\nxmlns="http://www.w3.org/TR/REC-html40">\r\n<head>\r\n<meta http-equiv=Content-Type content="text/html; charset=utf-8">\r\n<meta name=ProgId content=Excel.Sheet>\r\n<meta name=Generator content="Microsoft Excel 15">\r\n<style>\r\n<!--table\r\n\t{mso-displayed-decimal-separator:"\\.";}\r\n.xl65\r\n\t{mso-number-format:"\\@";}\r\n-->\r\n</style>\r\n</head>\r\n<body link="#0563C1" vlink="#954F72">\r\n<table border=0 cellpadding=0 cellspacing=0 width=288 style='border-collapse:\r\n collapse;width:216pt'>\r\n<!--StartFragment-->\r\n <col width=72 span=4 style='width:54pt'>\r\n${cells}\r\n <![if supportMisalignedColumns]>\r\n <tr height=0 style='display:none'>\r\n  <td width=72 style='width:54pt'></td>\r\n </tr>\r\n <![endif]>\r\n<!--EndFragment-->\r\n</table>\r\n</body>\r\n</html>`;
}

export const EXCEL: Clip = {
	html: excelHtml(` <tr height=18>
  <td height=18 class=xl65>品番</td>
  <td>名称</td>
  <td>数量</td>
  <td>日付</td>
 </tr>
 <tr height=36>
  <td height=36 class=xl65>001</td>
  <td width=72>六角ボルト|M6<br>
    長さ<span style='mso-spacerun:yes'>&nbsp; </span>20 と
  ワッシャー</td>
  <td align=right>1,200</td>
  <td align=right>2026/12/30</td>
 </tr>
 <tr height=18>
  <td height=18 class=xl65>A-2</td>
  <td></td>
  <td align=right>-5</td>
  <td></td>
 </tr>`).replace(/([^\r])\n/g, "$1\r\n"),
	text: '品番\t名称\t数量\t日付\r\n001\t"六角ボルト|M6\n長さ  20 とワッシャー"\t1,200\t2026/12/30\r\nA-2\t\t-5\t\r\n',
};

export const GOOGLE: Clip = {
	html: `<meta charset='utf-8'><google-sheets-html-origin><style type="text/css"><!--td {border: 1px solid #cccccc;}br {mso-data-placement:same-cell;}--></style><table xmlns="http://www.w3.org/1999/xhtml" cellspacing="0" cellpadding="0" dir="ltr" border="1" data-sheets-root="1"><colgroup><col width="100"/><col width="100"/></colgroup><tbody><tr style="height:21px;"><td style="overflow:hidden;" data-sheets-value="{&quot;1&quot;:2,&quot;2&quot;:&quot;名前&quot;}"><b>名前</b></td><td data-sheets-value="{&quot;1&quot;:2,&quot;2&quot;:&quot;リンク&quot;}">リンク</td></tr><tr style="height:21px;"><td>1行目<br/>2行目</td><td><a class="in-cell-link" href="https://example.com/a?b=1&amp;c=2" target="_blank">資料 [v1]</a></td></tr></tbody></table></google-sheets-html-origin>`,
	text: '名前\tリンク\n"1行目\n2行目"\t資料 [v1]',
};
