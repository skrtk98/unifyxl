# unifyxl

[English](README.md) | 日本語

結合セルの書式を失わずに、xlsx と xls を読み書きするライブラリです。

openpyxl で xlsx を読み込むと、結合範囲のうち左上以外のセルは背景色が消え、罫線も範囲の外周の部分しか残りません。そのまま保存すると、ファイルからも書式が消えます。unifyxl はシートの XML から各セルの書式を読み直して、元に戻します。

```text
結合範囲 B2:D3。全セルが黄色で、四辺に細い罫線（Excel で保存したファイル）

             openpyxl                  unifyxl
B2（左上）   黄色、罫線 左右上下       黄色、罫線 左右上下
C2           塗りなし、罫線 上だけ     黄色、罫線 左右上下
C3           塗りなし、罫線 下だけ     黄色、罫線 左右上下
```

同じ API で古い xls（xlrd + xlwt）も扱え、書式を保ったまま形式を変換できます。pandas と違い、値だけでなく次の情報も読み書きできます。

- 書式: フォント、背景色（塗りつぶし）、罫線、配置、表示形式
- セル結合（結合範囲の各セルの書式も含む）
- 列幅、行の高さ、ウィンドウ枠の固定
- テーマ色（xlsx ではテーマ参照のまま保持）
- 図形（xlsx のみ）: 位置、塗りつぶし、枠線、テキストの読み取りと編集、図形の追加と削除

## インストール

```sh
uv add unifyxl        # または pip install unifyxl
```

Python 3.11 以上が必要です。依存パッケージは openpyxl、xlrd、xlwt です。開発中の最新版を使う場合は `uv add git+https://github.com/skrtk98/unifyxl` でインストールします。

## 使い方

```python
import unifyxl
from unifyxl import (
    Alignment, Border, BorderStyle, Fill, Font, HorizontalAlignment, Side,
    ThemeColor, VerticalAlignment,
)

# 読み込み（形式は拡張子ではなく中身で判定）
wb = unifyxl.load_workbook("input.xls")      # .xlsx / .xlsm も同じ
ws = wb.active                                # wb["Sheet1"], wb[0] でも可

cell = ws["B2"]                               # ws.cell(2, 2), ws[2, 2] でも可
cell.value                                    # 値
cell.bg_color                                 # 背景色 Color（単色塗りのみ。なければ None）
cell.bg_color.rgb                             # "RRGGBB"
cell.font.bold, cell.font.color               # フォント
cell.border.bottom.style                      # "thin" など
cell.alignment.horizontal                     # "center" など
cell.number_format                            # "#,##0" など
cell.merged_range                             # 結合範囲 CellRange または None
ws.merged_ranges                              # シート内の結合範囲すべて

# 書き込み
ws["A1"] = "見出し"
ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
ws["A1"].bg_color = "4472C4"
ws["A2"].bg_color = wb.theme_color(ThemeColor.ACCENT1, tint=0.4)   # テーマ色（xlsx ではテーマ参照のまま保存）
ws["A1"].border = Border.all(BorderStyle.THIN, "000000")
ws["A1"].alignment = Alignment(HorizontalAlignment.CENTER, VerticalAlignment.CENTER)
ws.merge_cells("A1:D1")
ws.set_column_width("A", 20)
ws.set_row_height(1, 30)
ws.freeze_panes = "A2"

# 一部だけ変える（書式オブジェクトは不変。replace で新しいオブジェクトを作る）
ws["B2"].font = ws["B2"].font.replace(italic=True)

# 他のセルの書式を丸ごとコピー（形式をまたいでも可）
ws["C3"].style = ws["A1"].style

wb.save("output.xls")
wb.save("output.xlsx")                        # 拡張子が違えば変換して保存
```

xlsx のシートにある図形は、次のように読み取ります。

```python
for shape in ws.shapes:                       # テキストボックス、コネクタ、グループ、画像、グラフも含む
    shape.kind, shape.name, shape.text        # ShapeKind.SHAPE、"Rectangle 1"、"Hello"
    shape.anchor                              # 固定先のセル（行・列は 1 始まり）、またはシート上の位置
    shape.bounds                              # left、top、width、height（ポイント）
    shape.fill.kind, shape.fill.color         # FillKind.SOLID、Color（テーマのスタイルも解決する）
    shape.line.width, shape.line.fill.color   # 枠線
    shape.shapes                              # グループの中の図形

# 追加、編集、削除
from unifyxl import LineDash, ShapeFill, ShapeLine

box = ws.add_shape("B2:D5", "roundRect", text="こんにちは")   # add_text_box()、add_connector() もある
box.fill = ShapeFill.solid(wb.theme_color(ThemeColor.ACCENT2, tint=0.4))
box.line = ShapeLine(ShapeFill.solid("FF0000"), width=2, dash=LineDash.DASH)
box.text = "1 行目\n2 行目"                   # 先頭の文字の書式を引き継ぐ
box.anchor = "F2:H5"
box.rotation = 15
ws.remove_shape(box)
```

新規作成は `unifyxl.new_workbook("xlsx")` または `unifyxl.new_workbook("xls")` で行います。

## API の概要

| 対象 | 主な API |
|---|---|
| ブック | `sheetnames`, `worksheets`, `active`, `create_sheet()`, `remove_sheet()`, `del wb[name]`, `save()`, `convert()`, `format`, `theme_colors`, `theme_color()` |
| シート | `title`, `cell()`, `ws["A1"]`, `ws["A1:C3"]`, `iter_rows()`, `values()`, `append()`, `max_row`, `max_column`, `merge_cells()`, `unmerge_cells()`, `merged_ranges`, `get/set_column_width()`, `get/set_row_height()`, `freeze_panes` |
| セル | `value`, `style`, `font`, `fill`, `border`, `alignment`, `number_format`, `bg_color`, `merged_range`, `is_merged`, `is_formula`, `coordinate` |
| 書式 | `CellStyle(font, fill, border, alignment, number_format)`, `Font`, `Fill`（`Fill.solid(color)`）, `Border`（`Border.all(style, color)`）, `Side`, `Alignment`, `Color`（`Color.theme_color(index, tint)`） |

- 行番号と列番号は 1 始まりです。列は `"A"` と `1` のどちらでも指定できます。
- 書式の名前は `StrEnum` のメンバーです。`BorderStyle`、`FillPattern`、`HorizontalAlignment`、`VerticalAlignment`、`UnderlineStyle`、`VertAlign` があり、`BorderStyle.THIN` や `HorizontalAlignment.CENTER` のように指定します。各メンバーは OOXML の文字列と等しく（`BorderStyle.THIN == "thin"`）、セルから読み取った値も常にメンバーです。実行時は文字列（`Border.all("thin")`）も受け付け、不正な名前は `ValueError` になります。ただし mypy や Pyright などの型チェッカーはメンバーしか受け付けないので、打ち間違いを実行前に見つけられます。
- 色は `Color` 型で返します。`color.rgb` が `"RRGGBB"` の値です。`None` は「自動」です。
- 色を指定するときは `Color` のほか、`"RRGGBB"`、`"#rrggbb"`、`"AARRGGBB"`、`(r, g, b)` も受け付け、`Color` に変換します。
- `Color` 同士の `==` は、`rgb`、`theme`、`tint` がすべて一致するときだけ真です。文字列とは等しくなりません（`Color("FF0000") == "FF0000"` は偽）。見た目の色を比べるときは `color.rgb == "FF0000"` と書きます。
- xlsx のインデックス色は RGB の `Color` に変換して返します。RGB 色やインデックス色に tint が付いている場合は、tint を反映した RGB として返します（その色を含む書式を変えると、tint を反映済みの RGB で保存します。見た目の色は変わりません）。
- xlsx のテーマ色は、`color.theme`（テーマの色番号）と `color.tint`（-1.0〜1.0）を持つ `Color` として返します。`color.rgb` は tint を反映した RGB です。同じ見た目でも、テーマ色と RGB の色は `==` で等しくなりません。テーマ参照を外した色は `color.without_theme()`、書式全体は `style.without_theme()` で得られます。
- テーマ色を指定するには `wb.theme_color(ThemeColor.ACCENT1, tint=0.4)` を使います。`ThemeColor` は、セルが参照するテーマの色番号の `IntEnum` です。`LIGHT1`（0、lt1）、`DARK1`（1、dk1）、`LIGHT2`（2）、`DARK2`（3）、`ACCENT1`〜`ACCENT6`（4〜9）、`HYPERLINK`（10）、`FOLLOWED_HYPERLINK`（11）があり、`THEME_COLOR_NAMES` の順に並んでいます。テーマの XML では dk1 が先ですが、この番号では明るい色が先です。セルから読み取ったテーマ色の `color.theme` は `ThemeColor` です。RGB の値はそのブックのテーマから求めます。テーマの12色そのものは `wb.theme_colors` で、`"RRGGBB"` の文字列のタプルとして得られます。`Color.theme_color()` は Office 2007〜2010 の既定テーマ（openpyxl が新規ブックに書き込むテーマ）で RGB を求めます。
- テーマ色は xlsx にはテーマ参照のまま保存されるので、Excel でテーマを切り替えると色も追従します。書式の一部を変えたとき（`cell.font = cell.font.replace(bold=True)` など）も、テーマ参照は残ります。
- 行は 1〜1048576、列は 1〜16384（A〜XFD）の範囲で指定します。範囲外は `ValueError` になります。
- 結合範囲の左上以外のセルに値を書くと `MergedCellError` になります。
- 結合すると左上以外のセルの値と書式は消え、左上セルの罫線が外周のセルに引き継がれます。左上セルに右辺・下辺の罫線がなければ、右下セルの罫線を取り込みます（openpyxl の挙動に両形式をそろえています）。
- 単位: 列幅は Excel の文字数単位、行の高さはポイントです。行の高さは 0 より大きく 409.5 以下で指定します（0 は openpyxl が保存しないため指定できません。行を隠す機能は未対応です）。
- 内部オブジェクトが必要な場合は `wb.openpyxl_workbook`、`ws.openpyxl_worksheet`（xlsx のみ）を使えます。

## 形式ごとの違いと制限

### xlsx（openpyxl）
- 幅の指定がない列設定（グループ化や非表示だけの列など）は、openpyxl が幅 13 として読み込みます。このため `set_column_width(col, None)` で幅を消しても、そうした列は読み直すと 13 になります。
- openpyxl のオブジェクトを直接包んでいるため、触れていない部分（コメント、入力規則など）は openpyxl が保てる範囲で保存されます。
- 素の openpyxl は読み込み時に結合範囲の左上以外のセルの書式を捨てます（右下セルの右辺・下辺の罫線だけは左上セルへ移して残します）。このため、右上や左下のセルの罫線、塗りつぶし、表示形式などが消えます。unifyxl は読み込み後にシートの XML を読み直し、結合範囲の各セルにファイル上の書式を戻します。
- 書式の一部（`cell.font = ...` など）を変えたときは、代入した部品（フォント、塗りつぶし、罫線、配置、表示形式のどれか）だけを変更し、ほかの部品はそのまま残します。たとえば `cell.font = ...` では、グラデーション塗りつぶしなど unifyxl のモデルで表せない塗りつぶしも残ります。ただし、代入した部品の中にあるモデル外の設定は失われます（`cell.alignment = ...` では文字の方向、`cell.border = ...` では斜めの罫線）。
- グラデーション塗りつぶしは読み取れません（塗りつぶしなしとして返します）。
- テーマ自体（テーマの色の定義）は読み取りだけで、変更はできません。
- テーマの色は `srgbClr`、`sysClr`、`scrgbClr`、`hslClr` の表記を読み取れます。`prstClr` などそれ以外の表記の色と、`lumMod` などの色補正の子要素が付いた色は、既定テーマの色として扱い、警告を出します。
- テーマが画像（テクスチャの塗りつぶしなど）を参照している xlsx を読み込んで保存すると、画像は保存されず、テーマの XML には参照だけが残ります。openpyxl が読み込んだテーマの XML だけを書き戻すためです。形式を変換するときは、他のパーツを参照する（`r:embed` などの属性を持つ）テーマの XML は引き継がず、色の定義だけを引き継ぎます。

- 図形は、xlsx として保存すると、重なり順と参照先のパーツ（画像、SmartArt のデータなど）も含めて保持されます。openpyxl が読み込めた画像とグラフは、openpyxl のオブジェクトから書き出されます。画像のその他の設定（トリミング、名前、ハイパーリンクなど）は、ファイルの内容から引き継がれます。openpyxl が読み込めない画像（Pillow がない場合など）は、そのまま保持されます。
- フォームコントロール、OLE オブジェクト、スライサー、タイムラインは保持されません。必要なデータを openpyxl が捨てるためです。別の形式への変換や `convert()` では、図形はすべて失われます。どちらの場合も、書き込む前に `ShapeLossWarning` を出します。
- `wb.openpyxl_workbook.save()` で保存すると、この仕組みを通らないため図形は失われます。シート名を変えても、図形の中のシート参照（リンクするセルなど）は更新されません。グラフシート上の図形は保持されず、警告も出ません。
- 代入できる塗りつぶしは、単色と「なし」だけです。`paragraphs` に代入すると文字の書式はすべて置き換わり、テキストを代入するとセルへのリンクは外れます。コネクタを他の図形に接続することはできません。画像とグラフの追加には openpyxl を使います。グラフで変更できるのは、名前、代替テキスト、表示・非表示、位置だけです。読み込みまたは前回の保存のあとに、画像の同じ部分（塗りつぶしなど）を unifyxl と openpyxl の両方で変更した場合は、openpyxl での変更が保存されます。ファイル内の図形が古いアプリケーション向けの代替版を持つ場合（`mc:AlternateContent`）、編集されるのは読み取った版だけです。
- `shape.bounds` は、ファイルに保存された矩形です。保存されていない場合と、グラフの場合は、アンカーから計算しますが、列幅は近似値です。グラデーション、画像、パターンの塗りつぶしは、種類だけを返します。

### xls（xlrd + xlwt）
- 図形は読み取れません。`ws.shapes` は `UnsupportedFeatureError` になります。
- xlrd は読み込み専用、xlwt は書き出し専用です。そのため xls は読み込み時にメモリ上のモデルへ変換し、保存時に xlwt で作り直します。**グラフ、画像、コメント、入力規則、条件付き書式などは保存されません。**
- xlrd は数式を読めません。xls を読むと、数式のセルには最後に計算された値が入っています。`"=A1*2"` のような文字列を書き込むと、xlwt の数式として保存されます（xlwt が解釈できない数式は保存時に `ValueError`）。xlwt は計算結果を書かないため、unifyxl で xls から読み直すと空文字列になります。
- 色はパレット（56 色）に割り当てます。読み込んだファイルのパレットを引き継ぎ、表示形式の `[Color10]` などが参照する色は保持します。空きが足りない場合は、使用セル数の少ない色から最も近い色に置き換え、警告を出します。
- 上限は 65536 行 × 256 列、異なる書式の組み合わせは 4000 種類です。超えると `FormatLimitError` になります。xlsx から xls へ変換するときも同じです。ただし、上限を超える列の幅と行の高さの設定は、変換時に取り除きます。
- インデントは 15 までです（それより大きい値は 15 に丸めます）。
- 整数値の数値は `int` として返します（xlsx と結果をそろえるため）。
- xls にはテーマがないため、テーマ色は RGB の値だけを保存します。xls のファイルを読み込んだブックの `theme_colors` は、Office 2007〜2010 の既定テーマを返します。メモリ上のモデルではテーマ参照を保持するので、xls のブックで指定したテーマ色を xlsx として保存すると、テーマ参照のまま書き出されます。
- 形式を変換（`convert()`）すると、テーマの色の定義も引き継ぎます。独自テーマの xlsx をメモリ上で xls に変換してから xlsx に戻しても、テーマ参照の指す色は変わりません。ただし xls のファイルにはテーマを保存できないため、xls として保存して読み直すと、テーマ参照は消えて RGB の値だけになります。

### 共通
- 値には `str`、`int`、`float`、`bool`、`datetime`、`date`、`time`、`timedelta`、`Decimal`（`float` に変換）、`None` を使えます。NaN と無限大は `ValueError`、32767 文字を超える文字列は `FormatLimitError` になります。
- 日付や時刻を代入すると、表示形式が日付形式でない場合は `yyyy-mm-dd h:mm:ss` などを自動で設定します（openpyxl と同じ挙動）。読み込むと日付は `datetime`、1 未満の値は `time`、`[h]:mm:ss` のような経過時間の形式は `timedelta` で返ります。時刻の精度は両形式ともミリ秒です（openpyxl と同じく、保存して読み直すとマイクロ秒はミリ秒に丸まります）。
- 組み込みの表示形式 27〜36 と 50〜58 は、ファイルに書式コードがなく、Excel の言語によって表示が変わります。unifyxl は、日本語の書式コード（57 なら `[$-411]ge.m.d`）の日付として読み込みます。xlsx を保存するとき、変更していない表示形式の番号は変わりません（`wb.openpyxl_workbook.save()` で保存した場合は、日本語の書式コードになります）。xls の保存と形式の変換では、日本語の書式コードを書き込みます。
- `"=..."` で始まる文字列を代入すると数式、`"#DIV/0!"` などのエラー値の文字列を代入するとエラー値になります（openpyxl と同じ挙動）。ファイルから読んだ「= で始まる普通の文字列」は、保存や変換をしても文字列のまま扱います。
- 行や列の挿入・削除、斜めの罫線、セルの保護、ハイパーリンクには対応していません。

## ライセンス

MIT ライセンスです。詳しくは [LICENSE](https://github.com/skrtk98/unifyxl/blob/main/LICENSE) を参照してください。

## 開発

```sh
uv sync
uv run pytest
```
