# API リファレンス

すべて `import unifyxl` または `from unifyxl import ...` で使えます。行と列の番号は 1 始まりです。

## 関数

| 関数 | 説明 |
|---|---|
| `load_workbook(source, *, data_only=False)` | xlsx/xlsm または xls を開く。形式は中身で判定する。`source` はパスかバイナリのファイルオブジェクト。`data_only=True` で xlsx の数式の代わりに計算結果を返す |
| `new_workbook(format="xlsx")` | 新しいブックを作る。`format` は `"xlsx"` か `"xls"` |
| `detect_format(source)` | ファイルの形式（`"xlsx"` か `"xls"`）を返す。どちらでもなければ `UnsupportedFormatError` |
| `column_letter(index)` | 列番号を文字にする（`28` → `"AB"`） |
| `column_index(col)` | 列の文字を番号にする（`"AB"` → `28`）。整数はそのまま検証して返す |
| `coordinate(row, col)` | `(3, 2)` → `"B3"` |
| `parse_coordinate(coord)` | `"B3"` → `(3, 2)`（行, 列） |
| `normalize_color(value)` | 色の指定を `Color` に変換する。`None` は `None` のまま |

## `Workbook`（ブック）

| メンバー | 説明 |
|---|---|
| `format` | `"xlsx"` または `"xls"` |
| `sheetnames` | シート名のリスト |
| `worksheets` | シートのリスト |
| `active` | アクティブシート。シートか 0 始まりの位置を代入して変更する |
| `wb[name]` / `wb[i]` | 名前か 0 始まりの位置でシートを取得する |
| `del wb[name]` / `del wb[i]` | シートを削除する |
| `len(wb)`、`name in wb`、`for ws in wb` | シートの数、名前の有無、すべてのシート |
| `create_sheet(title=None, index=None)` | シートを追加して返す。`index` を省くと末尾 |
| `remove_sheet(ws)` | シートを削除する |
| `save(target, format=None)` | 保存する。形式は `format`、拡張子、`self.format` の順に決まり、違う形式なら変換する |
| `convert(format)` | 別の形式に変換したブックを返す |
| `theme_colors` | テーマの 12 色（`"RRGGBB"` の文字列のタプル） |
| `theme_color(index, tint=0.0)` | このブックのテーマで RGB を求めたテーマ色の `Color` を返す |
| `openpyxl_workbook` | 内部の `openpyxl.Workbook`（xlsx のみ） |

## `Worksheet`（シート）

| メンバー | 説明 |
|---|---|
| `title` | シート名（代入で変更できる） |
| `workbook` | このシートを持つブック |
| `ws["B3"]`、`ws[3, 2]` | `Cell` を返す |
| `ws["A1:C3"]` | 行ごとのセルのタプルのタプルを返す |
| `ws["B3"] = value`、`ws[3, 2] = value` | 値を書き込む |
| `cell(row, column, value=...)` | `Cell` を返す。`value` を渡すと書き込む。`column` は番号か文字 |
| `iter_rows(min_row=1, max_row=None, min_col=1, max_col=None, values_only=False)` | 1 行ずつセル（`values_only=True` なら値）のタプルを返す |
| `values()` | すべての値を 2 次元のリストで返す |
| `append(values)` | 最後の行の次の行に値を書き込む |
| `max_row`、`max_column` | 値か書式があるセル、または結合範囲を含む最大の行と列（空なら 0） |
| `merge_cells(ref)` | 結合して `CellRange` を返す |
| `unmerge_cells(ref)` | 結合を解除する |
| `merged_ranges` | 結合範囲（`CellRange`）のリスト |
| `merged_range_at(row, col)` | そのセルを含む結合範囲。なければ `None` |
| `get_column_width(col)`、`set_column_width(col, width)` | 列幅（文字数単位）。`None` は既定の幅 |
| `get_row_height(row)`、`set_row_height(row, height)` | 行の高さ（ポイント、409.5 まで）。`None` は既定の高さ |
| `freeze_panes` | ウィンドウ枠の固定位置（`"B2"` など）。`None` は固定なし |
| `shapes` | シート上の図形（`Shape`）のタプル（xlsx のみ） |
| `add_shape(anchor, geometry="rect", *, text="", fill=None, line=None, name=None)` | 図形を追加して返す（xlsx のみ） |
| `add_text_box(anchor, text="", *, fill=None, line=None, name=None)` | テキストボックスを追加して返す（xlsx のみ） |
| `add_connector(anchor, geometry="line", *, flip_horizontal=False, flip_vertical=False, line=None, name=None)` | 線やコネクタを追加して返す（xlsx のみ） |
| `remove_shape(shape)` | 図形を削除する（xlsx のみ） |
| `openpyxl_worksheet` | 内部の openpyxl のワークシート（xlsx のみ） |

## `Cell`（セル）

| メンバー | 説明 |
|---|---|
| `row`、`column`、`coordinate` | 行番号、列番号、`"B3"` 形式の座標 |
| `worksheet` | このセルを持つシート |
| `value` | 値（代入で書き込む） |
| `is_formula` | 数式のセルかどうか |
| `style` | 書式全体（`CellStyle`） |
| `font`、`fill`、`border`、`alignment`、`number_format` | 書式の各部品。代入すると、その部品だけを変える |
| `bg_color` | 単色の塗りつぶしの色（`Color` か `None`）。代入すると単色で塗る。`None` で塗りつぶしをなくす |
| `merged_range` | このセルを含む結合範囲。なければ `None` |
| `is_merged` | 結合範囲に含まれるかどうか |

## 書式のクラス

すべて不変のデータクラスで、`replace(**changes)` で一部を変えたコピーを作れます。色の引数には `Color`、`"RRGGBB"`、`"#RRGGBB"`、`"AARRGGBB"`、`(r, g, b)` を渡せます。

| クラス | フィールド（既定値） |
|---|---|
| `Font` | `name=None`、`size=None`、`bold=False`、`italic=False`、`underline=None`、`strike=False`、`color=None`、`vert_align=None` |
| `Fill` | `pattern=None`、`fg_color=None`、`bg_color=None`。`Fill.solid(color)` で単色、`background_color` で単色の色 |
| `Side` | `style=None`、`color=None` |
| `Border` | `left`、`right`、`top`、`bottom`（各 `Side()`）。`Border.all(style=BorderStyle.THIN, color=None)` で四辺に同じ線 |
| `Alignment` | `horizontal=HorizontalAlignment.GENERAL`、`vertical=VerticalAlignment.BOTTOM`、`wrap_text=False`、`shrink_to_fit=False`、`indent=0`、`text_rotation=0` |
| `CellStyle` | `font`、`fill`、`border`、`alignment`（各既定値）、`number_format="General"`。`without_theme()` でテーマ参照を外したコピー |

書式の名前は次の `StrEnum` で指定します。値の一覧は `list(BorderStyle)` のように取得できます。詳しくは [[書式]] を参照してください。

| 列挙型 | 対象 |
|---|---|
| `BorderStyle` | `Side.style`、`Border.all()` の線の種類 |
| `FillPattern` | `Fill.pattern` |
| `HorizontalAlignment`、`VerticalAlignment` | `Alignment.horizontal`、`Alignment.vertical` |
| `UnderlineStyle`、`VertAlign` | `Font.underline`、`Font.vert_align` |

## `Color`

| メンバー | 説明 |
|---|---|
| `Color(rgb, theme=None, tint=0.0)` | 色を作る。`tint` はテーマ色にだけ指定できる（-1.0〜1.0） |
| `Color.theme_color(index, tint=0.0)` | 既定テーマで RGB を求めたテーマ色を作る |
| `rgb` | `"RRGGBB"`（テーマ色では tint を反映した値） |
| `theme`、`tint`、`is_theme` | テーマの色番号（`ThemeColor`）、明るさの調整値、テーマ色かどうか |
| `without_theme()` | テーマ参照を外した同じ見た目の色 |

`==` は `rgb`、`theme`、`tint` がすべて一致するときだけ真です。文字列とは等しくなりません。

テーマの色番号は `ThemeColor`（`IntEnum`。`ThemeColor.ACCENT1 == 4` など）で指定できます。詳しくは [[色とテーマ色]] を参照してください。`THEME_COLOR_NAMES` はテーマの色番号の名前（`"lt1"`、`"dk1"`、…）のタプルです。

## 図形

詳しくは [[図形]] を参照してください。長さの単位はポイントです。

| クラス | 内容 |
|---|---|
| `Shape` | 図形の操作用オブジェクト。`kind`、`name`、`description`、`hidden`、`id`、`geometry`、`anchor`、`bounds`、`rotation`、`flip_horizontal`、`flip_vertical`、`fill`、`line`、`text`、`paragraphs`、`text_link`、`shapes`、`parent`、`worksheet` |
| `TwoCellAnchor(start, end, placement=Placement.MOVE_AND_SIZE)` | 左上と右下の点で決まる位置 |
| `OneCellAnchor(start, width, height)` | 左上の点と大きさ |
| `AbsoluteAnchor(left, top, width, height)` | シート上の位置と大きさ |
| `AnchorPoint(row, column, row_offset=0.0, column_offset=0.0)` | セルの中の点 |
| `ShapeAnchor` | 上の 3 つの位置の型の別名 |
| `ShapeBounds(left, top, width, height)` | シート上の矩形 |
| `ShapeFill(kind=FillKind.NONE, color=None, transparency=0.0)` | 塗りつぶし。`ShapeFill.solid(color, transparency=0.0)`、`ShapeFill.none()` |
| `ShapeLine(fill=ShapeFill(), width=0.75, dash=LineDash.SOLID)` | 枠線 |
| `TextParagraph(runs=(), alignment=None)` | 段落。`text` で文字列 |
| `TextRun(text, font_name=None, size=None, bold=None, italic=None, underline=None, color=None)` | 同じ書式の文字の並び |

`Shape` 以外は不変のデータクラスです（`ShapeFill`、`ShapeLine`、`TextParagraph`、`TextRun` は `replace()` で一部を変えたコピーを作れます）。

| 列挙型 | 値 |
|---|---|
| `ShapeKind` | `SHAPE`、`TEXT_BOX`、`CONNECTOR`、`GROUP`、`PICTURE`、`CHART`、`OTHER` |
| `FillKind` | `NONE`、`SOLID`、`GRADIENT`、`PICTURE`、`PATTERN` |
| `LineDash` | `SOLID`、`DOT`、`DASH`、`LONG_DASH`、`DASH_DOT`、`LONG_DASH_DOT`、`LONG_DASH_DOT_DOT`、`SYSTEM_DASH`、`SYSTEM_DOT`、`SYSTEM_DASH_DOT`、`SYSTEM_DASH_DOT_DOT` |
| `Placement` | `MOVE_AND_SIZE`、`MOVE`、`FREE` |
| `TextAlignment` | `LEFT`、`CENTER`、`RIGHT`、`JUSTIFY`、`JUSTIFY_LOW`、`DISTRIBUTED`、`THAI_DISTRIBUTED` |

## `CellRange`

| メンバー | 説明 |
|---|---|
| `CellRange(min_row, min_col, max_row, max_col)` | 範囲を作る（終端を含む） |
| `CellRange.parse(ref)` | `"A1:C3"` や `"B2"` から作る |
| `min_row`、`min_col`、`max_row`、`max_col` | 範囲の端 |
| `coord`、`str(r)` | `"A1:C3"` |
| `start` | 左上の `(行, 列)` |
| `size` | `(行数, 列数)` |
| `(row, col) in r`、`"B2" in r` | セルが範囲内か |
| `cells()` | 範囲内のすべての `(行, 列)` |
| `intersects(other)` | 別の範囲と重なるか |

## 例外

| 例外 | 説明 |
|---|---|
| `UnifyXLError` | unifyxl 独自の例外の基底クラス |
| `MergedCellError` | 結合範囲の左上以外のセルに値を書き込んだ |
| `FormatLimitError` | 形式の上限を超えた（`ValueError` のサブクラスでもある） |
| `UnsupportedFormatError` | xlsx でも xls でもないファイル（`ValueError` のサブクラスでもある） |
| `UnsupportedFeatureError` | その形式で扱えない機能（xls の図形）。`NotImplementedError` のサブクラスでもある |
| `ShapeLossWarning` | 保存や変換で図形が失われるときの警告（`UserWarning` のサブクラス） |
