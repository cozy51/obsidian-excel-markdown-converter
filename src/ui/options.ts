import type { App } from "obsidian";
import {
	CONFLICT_LABELS, LAYOUT_LABELS, LINK_LABELS, MODE_LABELS, ORIGINAL_LABELS, REPORT_LABELS, SHEET_MODE_LABELS,
	type PluginSettings,
} from "../settings";
import { choice, folderSetting, toggle } from "./common";

type Save = () => void;

/** ExcelからMarkdownへの変換設定。設定画面と変換画面で共用する（変換画面では主要な項目だけを表示）。 */
export function excelToMdOptions(el: HTMLElement, s: PluginSettings, save: Save, full: boolean): void {
	const o = s.excelToMd;
	const flag = (key: { [K in keyof typeof o]-?: (typeof o)[K] extends boolean ? K : never }[keyof typeof o], name: string, desc: string): void => void toggle(el, name, full ? desc : "", o[key], (v) => ((o[key] = v), save()));
	choice(el, "出力ファイルの分け方", full ? "分割すると、並び順の番号とシート名を付けたファイル（例: ブック名_01_シート名.md）を、シートの数だけ作成します。" : "", LAYOUT_LABELS, o.layout, (v) => ((o.layout = v), save()));
	choice(el, "変換方式", full ? "情報保持を優先すると、数式と色をPower Tablesで使える形式で表に含めます。読みやすさを優先すると、数式や色は補助メタデータだけに保存します。" : "", MODE_LABELS, o.mode, (v) => ((o.mode = v), save()));
	flag("lightenLarge", "大きいブックを自動で軽くする", "表のセルが合計5,000を超えるときは、上の2つの設定にかかわらず、表に色と数式を含めず、末尾に続く入力待ちのひな形の行を省きます。それでも5,000を超えるときは、シートごとに分割します。省いた情報は補助メタデータに保存します。無効にすると、ノートを開いたときにObsidianが動かなくなることがあります。");
	flag("extractImages", "画像を抽出する", "シート内の画像を元の形式のまま保存し、表の後に表示します。");
	flag("saveMeta", "補助メタデータを保存する", "書式・数式・列幅・結合などをJSONファイルに保存し、Excelへ戻すときに復元します。無効にすると、これらの情報は失われます。");
	if (!full) return;
	flag("includeHiddenSheets", "非表示シートを出力する", "無効にすると本文には出力せず、補助メタデータだけに保存します。");
	flag("includeHiddenCells", "非表示の行・列を出力する", "無効にすると本文には出力せず、補助メタデータだけに保存します。");
	flag("removeBlank", "不要な空白行・空白列を除く", "表の外側や間にある、値のない行と列を取り除きます。");
	flag("splitTables", "離れた表を別の表に分ける", "空白行や空白列で区切られた範囲を、それぞれ独立した表にします。");
	flag("keepFormulas", "数式を保持する", "数式を補助メタデータに保存し、情報保持を優先する方式では表にも含めます。");
	flag("keepResults", "計算結果を表示する", "無効にすると、数式のセルには結果の代わりに数式を表示します。");
	flag("embedColors", "セルの色を含める", "情報保持を優先する方式で、背景色と文字色を表に含めます。");
	flag("keepComments", "コメントを出力する", "セルのコメントを、表の後に一覧で出力します。");
	flag("addProperties", "変換元の情報をプロパティに追加する", "変換元のファイル名と補助メタデータへのリンクを追加します。Excelへ戻すときの復元に使います。");
	choice(el, "結合セルの表示", "Markdownの表には結合がないため、表示方法を選びます。結合の範囲は補助メタデータに保存します。クリップボードからの貼り付けにも使います。", { topleft: "左上のセルだけに値を表示する", repeat: "結合した範囲のすべてに値を表示する" }, o.mergedCells, (v) => ((o.mergedCells = v), save()));
	choice(el, "日付の表示", "", { iso: "2026-12-27 の形式にそろえる", excel: "Excelの表示形式に合わせる" }, o.dateStyle, (v) => ((o.dateStyle = v), save()));
	choice(el, "画像リンクの形式", "", { wiki: "Obsidian形式 ![[画像.png]]", markdown: "標準Markdown形式 ![](画像.png)" }, s.imageLink, (v) => ((s.imageLink = v), save()));
}

export function mdToExcelOptions(el: HTMLElement, s: PluginSettings, save: Save, full: boolean): void {
	const o = s.mdToExcel;
	const flag = (key: { [K in keyof typeof o]-?: (typeof o)[K] extends boolean ? K : never }[keyof typeof o], name: string, desc: string): void => void toggle(el, name, full ? desc : "", o[key], (v) => ((o[key] = v), save()));
	choice(el, "シートの分け方", full ? "見出しごとに作成すると、見出しをシート名に使います。" : "", SHEET_MODE_LABELS, o.sheetMode, (v) => ((o.sheetMode = v), save()));
	flag("includeText", "表以外の説明文を出力する", "段落・箇条書き・小見出しなどを、表と同じシートに出力します。");
	flag("restoreFormats", "数式・書式を復元する", "補助メタデータがある場合に、数式・書式・結合・列幅などを元の状態へ戻します。");
	flag("restoreImages", "画像を挿入する", "Vault内のPNG・JPEG・GIF画像をシートに挿入します。");
	if (!full) return;
	flag("autoWidth", "列幅を自動調整する", "補助メタデータに列幅がない列を、文字数に合わせて調整します。");
	flag("autoHeight", "行の高さを自動調整する", "改行や折り返しに合わせて、行の高さを調整します。");
	flag("emphasizeHeader", "見出し行を強調する", "見出し行を太字にし、背景色を付けます。");
	flag("borders", "罫線を付ける", "表のセルに細い罫線を付けます。");
	flag("freezeHeader", "見出し行を固定する", "表が先頭にあるシートで、スクロールしても見出し行を表示します。");
	flag("autoFilter", "オートフィルターを付ける", "表が1つだけのシートに、絞り込みのボタンを付けます。");
}

export function clipboardOptions(el: HTMLElement, s: PluginSettings, save: Save): void {
	const o = s.clipboard;
	const flag = (key: keyof typeof o, name: string, desc: string): void => void toggle(el, name, desc, o[key], (v) => ((o[key] = v), save()));
	flag("enabled", "クリップボード変換機能", "Excelなどでコピーした表をMarkdownの表として貼り付け、Markdownの表をExcel用にコピーします。無効にすると、自動変換・メニュー・コマンドがすべて使えなくなります。");
	flag("autoPaste", "貼り付け時の自動変換", "Ctrl+V（Command+V）で、Excelなどの2列以上の表をMarkdownの表に変換します。無効にしても、メニューとコマンドの「Markdown表として貼り付け」は使えます。");
	flag("header", "1行目をヘッダーとして使用", "無効にすると、空の見出し行を付け、1行目からをデータにします。");
	flag("keepLineBreaks", "セル内改行の保持", "セルの中の改行を <br> で残します。無効にすると空白に置き換えます。");
	flag("keepEmptyCells", "空白セルの保持", "無効にすると、すべてのセルが空白の列を取り除きます。");
	flag("keepEmptyRows", "空白行の保持", "無効にすると、すべてのセルが空白の行を取り除きます。");
	flag("alignColumns", "Markdown表の列幅整形", "空白を補い、ソースモードで列がそろって見えるようにします。全角文字は2文字分として数えます。");
	flag("menu", "右クリックメニューの表示", "エディタの右クリックメニューに「Markdown表として貼り付け」と「Excel用の表としてコピー」を表示します。");
	flag("notify", "変換完了通知", "無効にしても、変換できなかった理由は通知します。");
	flag("safeCopy", "Excelへの安全な文字列コピー", "Excel用にコピーするとき、「=」などで始まる文字が数式として実行されることと、「001」や「1-2」が数値や日付に変わることを防ぎます。");
}

export function commonOptions(app: App, el: HTMLElement, s: PluginSettings, save: Save): void {
	const folder = (key: "outputFolder" | "imageFolder" | "metaFolder" | "backupFolder" | "reportFolder", name: string, desc: string, placeholder = ""): void => void folderSetting(app, el, name, desc, s[key], (v) => ((s[key] = v), save()), placeholder);
	folder("outputFolder", "変換先の保存場所", "空欄にすると、変換元と同じフォルダに保存します。", "変換元と同じ");
	folder("imageFolder", "画像の保存場所", "Vault直下からの位置です。「./」で始めると、変換先のフォルダからの位置になります。", "attachments");
	folder("metaFolder", "補助メタデータの保存場所", "指定方法は画像の保存場所と同じです。", "attachments/excel-meta");
	folder("backupFolder", "バックアップの保存場所", "元ファイルをバックアップへ移動するときと、既存のExcelを上書きするときに使います。");
	folder("reportFolder", "レポートの保存場所", "変換レポートを保存するときに使います。");
	choice(el, "変換後の元ファイル", "メニューで「変換」を選んだときの処理です。", ORIGINAL_LABELS, s.original, (v) => ((s.original = v), save()));
	const { keep: _keep, ...replace } = ORIGINAL_LABELS;
	choice(el, "置換するときの元ファイル", "メニューの「ExcelをMarkdownに変換し、元のExcelを…」を選んだときの処理です。メニューの文字もこの設定に合わせて変わります。完全に削除する場合は、毎回確認します。", replace, s.replaceAction, (v) => ((s.replaceAction = v), save()));
	choice(el, "リンクの更新", "元ファイルを指すリンクを、変換先を指すように書き換えます。同名の別ファイルへのリンクは変更しません。", LINK_LABELS, s.links, (v) => ((s.links = v), save()));
	choice(el, "同名のファイルがあるとき", "", CONFLICT_LABELS, s.conflict, (v) => ((s.conflict = v), save()));
	toggle(el, "変換前に確認画面を表示する", "無効にすると、メニューを選んだ時点で設定どおりに変換します。", s.confirm, (v) => ((s.confirm = v), save()));
	choice(el, "変換レポートの自動保存", "保存しない場合も、変換後の通知の「詳細を表示」で結果を確認できます。", REPORT_LABELS, s.saveReport, (v) => ((s.saveReport = v), save()));
	toggle(el, "変換後に通知を表示する", "無効にしても、エラーは通知します。", s.notify, (v) => ((s.notify = v), save()));
}
