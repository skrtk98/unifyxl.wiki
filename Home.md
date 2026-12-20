# unifyxl Wiki

unifyxl は、xlsx（openpyxl）と xls（xlrd + xlwt）を同じ API で読み書きするための Python ライブラリです。
pandas と違い、値だけでなく、書式（フォント、背景色、罫線、配置、表示形式）、セル結合、列幅、行の高さ、ウィンドウ枠の固定も扱えます。xlsx では図形の読み取りと編集もできます。

この Wiki では、README より細かい使い方を説明します。概要だけを知りたい場合は [README](https://github.com/skrtk98/unifyxl/blob/main/README.ja.md) を参照してください。

## 最小の例

```python
import unifyxl
from unifyxl import Font

wb = unifyxl.load_workbook("input.xls")   # xlsx でも同じ
ws = wb.active

print(ws["B2"].value, ws["B2"].bg_color, ws.merged_ranges)

ws["A1"] = "見出し"
ws["A1"].font = Font(bold=True, color="FFFFFF")
ws["A1"].bg_color = "4472C4"
ws.merge_cells("A1:D1")

wb.save("output.xlsx")                    # 拡張子が違えば変換して保存
```

## ページ一覧

| ページ | 内容 |
|---|---|
| [[インストール]] | 必要な環境とインストール方法 |
| [[ブックとシート]] | 読み込み、新規作成、保存、シートの追加・削除・並び、アクティブシート |
| [[セルの値]] | セルの指定方法、値の型、日付と時刻、数式とエラー値、範囲の読み書き |
| [[書式]] | フォント、塗りつぶし、罫線、配置、表示形式、書式のコピーと一部変更 |
| [[色とテーマ色]] | `Color` 型、色の指定方法、テーマ色、xls のパレット |
| [[セル結合]] | 結合と解除、結合情報の取得、結合時の書式の扱い |
| [[列幅と行の高さ]] | 列幅、行の高さ、ウィンドウ枠の固定 |
| [[図形]] | xlsx の図形の読み取り、編集、追加、削除 |
| [[形式の変換]] | xlsx と xls の相互変換で引き継がれるもの |
| [[形式ごとの違いと制限]] | xlsx と xls それぞれの制限、未対応の機能 |
| [[APIリファレンス]] | 公開 API の一覧 |

## 基本的な考え方

- **xlsx と xls で同じコードが動きます。** 読み込んだブックの形式は `wb.format`（`"xlsx"` または `"xls"`）で分かります。
- **行と列の番号は 1 始まりです。** 列は `"A"` でも `1` でも指定できます。
- **書式オブジェクトは変更できません（不変）。** 一部だけ変えるときは `replace()` で新しいオブジェクトを作り、セルに代入し直します（[[書式]]）。
- **色は `Color` 型で返ります。** 見た目の色は `color.rgb`（`"RRGGBB"`）で比べます（[[色とテーマ色]]）。
