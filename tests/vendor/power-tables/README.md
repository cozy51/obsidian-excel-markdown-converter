# Power Tables 互換性テスト用のコード

`cells.ts` は [Power Tables](https://github.com/obsidian-power-plugins/obsidian-power-tables) 1.60.0（コミット 63c6cd7、MITライセンス）の `src/cells.ts` を無改変で複製したものです。
変換後のMarkdownテーブルを、Power Tables自身の処理で編集・再計算できることを自動テストで確認するためだけに使用しています。プラグイン本体（main.js）には含まれません。
