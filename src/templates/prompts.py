"""
Docproof 用プロンプト定義集・グリッド設定。

  VISUAL_REVIEW_PROMPT — Gemini API によるビジョン検証プロンプト
  GRID_SIZES           — 対応グリッドサイズ定義
"""

# ---------------------------------------------------------------------------
# グリッドサイズ定義
#
# テーブルセルのみ結合。テキスト・罫線は結合なし。
# ---------------------------------------------------------------------------
GRID_SIZES = {
    # =========================================================================
    # A4 (595pt x 842pt) — 67列 x 53行
    #   セル幅: 595/67 = 8.88pt ≈ 3.13mm
    #   セル高: 842/53 = 15.89pt ≈ 5.60mm
    # =========================================================================
    "fine": {
        "col_width_mm": "3.13",
        "row_height_mm": "5.60",
        "max_cols": 67,
        "max_rows": 53,
        "max_cols_landscape": 80,
        "max_rows_landscape": 45,
        "excel_col_width": 1.25,
        "excel_row_height": 15.75,
        "margin_left": 0.43,
        "margin_right": 0.43,
        "margin_top": 0.41,
        "margin_bottom": 0.41,
        "default_font_size": 7,
        "font_name": "MS Gothic",
        "position_tolerance_cells": "1\u301c2",
    },
    # A3: 100列 x 75行 (A4 と同じセルサイズ)
    #   セル幅: 842/100 = 8.42pt ≈ 2.97mm
    #   セル高: 1190/75 = 15.87pt ≈ 5.60mm
    "fine_a3": {
        "col_width_mm": "2.97",
        "row_height_mm": "5.60",
        "max_cols": 100,
        "max_rows": 75,
        "max_cols_landscape": 120,
        "max_rows_landscape": 67,
        "excel_col_width": 1.25,
        "excel_row_height": 15.75,
        "margin_left": 0.43,
        "margin_right": 0.43,
        "margin_top": 0.41,
        "margin_bottom": 0.41,
        "default_font_size": 7,
        "font_name": "MS Gothic",
        "position_tolerance_cells": "2",
    },
}


# ---------------------------------------------------------------------------
# Gemini API 視覚検証プロンプト
# Sheetling の VISUAL_REVIEW_PROMPT を Gemini 自動呼出し用に最適化。
# {page_number}, {max_rows}, {max_cols}, {col_width_mm}, {row_height_mm},
# {position_tolerance_cells}, {content_max_row}, {content_max_col} を埋める。
# ---------------------------------------------------------------------------
VISUAL_REVIEW_PROMPT = """\
以下の2枚の画像を比較し、罫線（枠線）の差異を報告してください。

- 画像1: PDFの原本（ページ {page_number}）
- 画像2: 自動生成した罫線プレビュー（ページ {page_number}）

## 画像2（罫線プレビュー）の見方

- 薄いグレーの点線はグリッド背景線です。**罫線ではありません。無視してください。**
- 太い黒線のみが罫線（枠線）です。
- グリッドサイズ: {max_rows} 行 x {max_cols} 列（1マス = {col_width_mm}mm x {row_height_mm}mm）

### 座標の読み方

赤いラベルは **セルの中央** に表示されており、**ラベルの数値 = JSON の `row`/`col` 値** に直接対応します。
ラベルのないセルはその前後の数値から数えてください（例: ラベル `10` の3つ右 → `col=13`）。
左上セルが `(row=1, col=1)`、右・下方向に増加します。

## 判定基準

### 報告すべきもの

1. **`add_border`**: PDF に存在するが、プレビューに描画されていない罫線
2. **`remove_border`**: プレビューに描画されているが、PDF に存在しない罫線。特に以下を積極的に検出してください:
   - **テーブル枠の外に飛び出している短い線分**（1〜3セル程度の余分な縦線・横線）
   - テーブルの内部罫線がテーブル外枠を超えてはみ出している線
   - PDF のどこにも対応する線がない孤立した短い線分

### 報告しないもの

- テキスト・文字の差異（フォント・配置・内容の違い）
- グリッド背景線（薄いグレー線）
- 罫線の位置が {position_tolerance_cells} セルずれている程度の微小なズレ
- PDF の薄い飾り線・影

## 座標の範囲制約

有効範囲: **row: 1〜{content_max_row}、col: 1〜{content_max_col}**
この範囲外の座標は指定しないでください。

## 出力形式

差異がない場合は `{{"corrections": []}}` のみ出力してください。

### フィールド名
- 列の終端: **`end_col`**（`col_end` は誤り）
- 行の終端: **`end_row`**（`row_end` は誤り）

### フォーマット

```json
{{
  "corrections": [
    {{
      "action": "add_border",
      "page": {page_number},
      "row": <開始行>,
      "end_row": <終了行>,
      "col": <開始列>,
      "end_col": <終了列>,
      "borders": {{"top": true, "bottom": true, "left": true, "right": true}}
    }},
    {{
      "action": "remove_border",
      "page": {page_number},
      "row": <開始行>,
      "end_row": <終了行>,
      "col": <開始列>,
      "end_col": <終了列>
    }}
  ]
}}
```

【最重要】出力はJSONのみ。説明文・前置き・コードブロック記号は一切不要です。
【最重要】フィールド名は `end_col`・`end_row` を使用すること。"""
