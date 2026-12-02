# Excel AIアシスタント（試作品）

新入社員向けの、Excelの中で動くAIアシスタントです。Excelのホームタブに「AIアシスタント」ボタンが追加され、右側にチャット欄が開きます。AIはClaude（Anthropic）を使います。

## できること
1. 添付したデータ（CSV・Excel・PDF・画像・テキスト）を読み込んでシートに書き込む
2. 表の集計（合計・平均・件数など、数式で作成）
3. 関数の意味を説明
4. やりたいことから関数を作って入力
5. 表の見た目を整える（見出し・罫線・列幅・数字の形式）
6. グラフ作成
7. 並べ替え・絞り込み
8. 重複行の削除
9. 入力ミス・空欄のチェック（セルに色付け）
10. Excel操作の質問に回答

## 構成
- `src/taskpane.js` … チャット画面とAIのやりとり
- `src/excelTools.js` … AIが使うExcel操作（12種類）
- `src/files.js` … 添付ファイルの読み込み（Shift_JISのCSVにも対応）
- `static/` … 画面（HTML/CSS）とアイコン
- `manifest.template.xml` … Excelに登録するための設定ファイルのひな形
- `test/` … Excelの代わりの模型と、AIの返事を模した自動テスト

## ビルド
```
npm install
BASE_URL=https://<公開先のURL> ./build.sh
```
`docs/` の中身を HTTPS で公開し（GitHub Pages）、`docs/manifest.xml` をExcelに読み込ませます。

## 注意
- APIキーは各PCのExcel内に保存されます。社内展開の段階では、キーを社員に配らずに済むよう中継サーバーを置くのがおすすめです。
- Excelの「元に戻す」はアドインの操作に効かないことがあるため、上書きや削除はAIが確認してから行う作りにしています。
