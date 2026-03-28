"""
方眼紙 Excel レンダリングモジュール（結合セル方式）。

グリッドは座標精度のためだけに存在し、
テキスト・罫線は必要な範囲のセルを結合して配置する。
"""

from __future__ import annotations

import re
import zipfile
import shutil
from pathlib import Path

from src.utils.logger import get_logger

logger = get_logger(__name__)


# ---------------------------------------------------------------------------
# Excel Online 互換修正
# ---------------------------------------------------------------------------
def _fix_empty_cell_type_attr(xlsx_path: str) -> None:
    """openpyxl が空セルに付与する t="n" 属性を除去する。"""
    pat = re.compile(r'(<c\s+r="[^"]+"\s+s="\d+"\s+)t="n"\s*(/>)')
    tmp = xlsx_path + '.tmp_fix'
    with zipfile.ZipFile(xlsx_path, 'r') as zin, \
         zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith('xl/worksheets/') and item.filename.endswith('.xml'):
                text = data.decode('utf-8')
                text = pat.sub(r'\1\2', text)
                data = text.encode('utf-8')
            zout.writestr(item, data)
    shutil.move(tmp, xlsx_path)


# ---------------------------------------------------------------------------
# メイン Excel レンダリング関数（結合セル方式）
# ---------------------------------------------------------------------------
def render_layout_to_xlsx(layout: list, grid_params: dict, output_path: str) -> None:
    """
    レイアウト JSON を openpyxl で Excel ファイルに描画する。
    テキスト・罫線とも結合セルを使用して配置する。

    COL_OFFSET  = 1  （左1マス余白）
    ROW_PADDING = 1  （ページ上部1マス余白）
    """
    from openpyxl import Workbook
    from openpyxl.styles import Border, Side, Alignment, Font
    from openpyxl.worksheet.pagebreak import Break
    from openpyxl.utils import get_column_letter

    COL_OFFSET = 1
    ROW_PADDING = 1
    max_rows = grid_params['max_rows']
    col_width = grid_params.get('excel_col_width', 0.875)
    row_height = grid_params.get('excel_row_height', 10.5)
    paper_size = grid_params.get('paper_size', 9)
    orientation = grid_params.get('orientation', 'portrait')
    default_font_size = grid_params.get('default_font_size', 7)
    font_name = grid_params.get('font_name', 'MS Gothic')
    margin_left = grid_params.get('margin_left', 0.43)
    margin_right = grid_params.get('margin_right', 0.43)
    margin_top = grid_params.get('margin_top', 0.41)
    margin_bottom = grid_params.get('margin_bottom', 0.41)

    total_pages = len(layout)

    wb = Workbook()
    ws = wb.active
    ws.sheet_format.defaultColWidth = col_width
    ws.sheet_format.defaultRowHeight = row_height
    ws.sheet_format.customHeight = True
    ws.sheet_view.showGridLines = True

    thin = Side(style='thin')

    def _set_border_side(row: int, col: int, **sides) -> None:
        if row < 1 or col < 1:
            return
        try:
            cell = ws.cell(row=row, column=col)
            ex = cell.border
            cell.border = Border(
                top=sides.get('top', ex.top),
                bottom=sides.get('bottom', ex.bottom),
                left=sides.get('left', ex.left),
                right=sides.get('right', ex.right),
            )
        except AttributeError:
            pass

    def _draw_border(s_row: int, e_row: int, s_col: int, e_col: int, borders: dict) -> None:
        """罫線を描画する。e_row, e_col は exclusive。"""
        has_top = borders.get('top', True)
        has_bottom = borders.get('bottom', True)
        has_left = borders.get('left', True)
        has_right = borders.get('right', True)
        if has_top:
            for c in range(s_col, e_col):
                _set_border_side(s_row, c, top=thin)
        if has_bottom:
            for c in range(s_col, e_col):
                _set_border_side(e_row - 1, c, bottom=thin)
        if has_left:
            for r in range(s_row, e_row):
                _set_border_side(r, s_col, left=thin)
        if has_right:
            for r in range(s_row, e_row):
                _set_border_side(r, e_col - 1, right=thin)

    max_used_row = 0
    max_used_col = 0

    for page_layout in layout:
        page_num = page_layout.get('page_number', 1)
        row_offset = (page_num - 1) * max_rows + ROW_PADDING

        # 1. border_rect を処理（罫線描画のみ、結合なし）
        for elem in page_layout.get('elements', []):
            if elem.get('type') != 'border_rect':
                continue
            s_row = elem.get('row', 1) + row_offset
            e_row_v = elem.get('end_row', 1) + row_offset
            s_col = elem.get('col', 1) + COL_OFFSET
            e_col_v = elem.get('end_col', 1) + COL_OFFSET
            borders = elem.get('borders', {'top': True, 'bottom': True, 'left': True, 'right': True})
            _draw_border(s_row, e_row_v, s_col, e_col_v, borders)
            max_used_row = max(max_used_row, e_row_v)
            max_used_col = max(max_used_col, e_col_v)

        # 2. text を処理（結合なし、単一セルに配置）
        for elem in page_layout.get('elements', []):
            if elem.get('type') != 'text':
                continue

            r = elem.get('row', 1) + row_offset
            c = elem.get('col', 1) + COL_OFFSET
            end_col = elem.get('end_col', elem.get('col', 1) + 1) + COL_OFFSET
            end_row = elem.get('end_row', elem.get('row', 1) + 1) + row_offset

            try:
                cell = ws.cell(row=r, column=c)
                cell.value = elem.get('content', '')

                if elem.get('is_vertical'):
                    cell.alignment = Alignment(
                        text_rotation=255, vertical='top', wrap_text=False,
                    )
                else:
                    cell.alignment = Alignment(
                        horizontal='left', vertical='top',
                        wrap_text=False,
                    )

                resolved_font_name = elem.get('font_name') or font_name
                raw_font_size = elem.get('font_size') or default_font_size
                max_font_size = row_height * 0.72
                resolved_font_size = min(float(raw_font_size), max_font_size)
                font_kwargs = {
                    'name': resolved_font_name,
                    'size': resolved_font_size,
                }
                if elem.get('font_color'):
                    font_kwargs['color'] = elem['font_color']
                cell.font = Font(**font_kwargs)
            except AttributeError:
                pass

            max_used_row = max(max_used_row, end_row)
            max_used_col = max(max_used_col, end_col)

    # ページブレーク
    for pn in range(1, total_pages):
        ws.row_breaks.append(Break(id=pn * (max_rows + ROW_PADDING)))

    # 印刷設定
    ws.page_setup.paperSize = paper_size
    ws.page_setup.orientation = orientation
    ws.page_margins.left = margin_left
    ws.page_margins.right = margin_right
    ws.page_margins.top = margin_top
    ws.page_margins.bottom = margin_bottom

    if max_used_row > 0 and max_used_col > 0:
        ws.print_area = f"A1:{get_column_letter(max_used_col)}{max_used_row}"

    wb.save(output_path)
    _fix_empty_cell_type_attr(output_path)
    logger.info(f"[render_layout] Excel生成完了: {output_path} ({total_pages} ページ)")


# ---------------------------------------------------------------------------
# 罫線プレビュー画像生成
# ---------------------------------------------------------------------------
def generate_border_preview(
    page_layout: dict,
    grid_params: dict,
    output_path: str,
    pdf_image_path: str | None = None,
    row_shift: int = 0,
    col_shift: int = 0,
) -> None:
    """layout の border_rect 要素を PIL キャンバスに描画する。"""
    from PIL import Image, ImageDraw, ImageFont

    max_c = int(grid_params.get('max_cols', 100))
    max_r = int(grid_params.get('max_rows', 80))

    if pdf_image_path and Path(pdf_image_path).exists():
        with Image.open(pdf_image_path) as ref:
            img_w, img_h = ref.size
        cell_w = img_w / max_c
        cell_h = img_h / max_r
    else:
        cell_w = 12.0
        cell_h = 12.0
        img_w = int(cell_w * max_c) + 1
        img_h = int(cell_h * max_r) + 1

    img = Image.new('RGB', (img_w, img_h), 'white')
    draw = ImageDraw.Draw(img)

    def cx(col: float) -> int: return int(col * cell_w)
    def cy(row: float) -> int: return int(row * cell_h)

    # グリッド背景線（10セルごとに表示して見やすく）
    for c in range(0, max_c + 1, 5):
        x = cx(c)
        draw.line([(x, 0), (x, img_h)], fill='#E8E8E8', width=1)
    for r in range(0, max_r + 1, 5):
        y = cy(r)
        draw.line([(0, y), (img_w, y)], fill='#E8E8E8', width=1)

    # 罫線描画
    border_width = max(2, int(min(cell_w, cell_h) / 5))
    for elem in page_layout.get('elements', []):
        if elem.get('type') != 'border_rect':
            continue
        r1 = cy(elem['row'] - 1 + row_shift)
        r2 = cy(elem['end_row'] - 1 + row_shift)
        c1 = cx(elem['col'] - 1 + col_shift)
        c2 = cx(elem['end_col'] - 1 + col_shift)
        borders = elem.get('borders', {'top': True, 'bottom': True, 'left': True, 'right': True})
        if borders.get('top', True):
            draw.line([(c1, r1), (c2, r1)], fill='black', width=border_width)
        if borders.get('bottom', True):
            draw.line([(c1, r2), (c2, r2)], fill='black', width=border_width)
        if borders.get('left', True):
            draw.line([(c1, r1), (c1, r2)], fill='black', width=border_width)
        if borders.get('right', True):
            draw.line([(c2, r1), (c2, r2)], fill='black', width=border_width)

    # コンテンツ範囲外グレーアウト
    border_elems = [e for e in page_layout.get('elements', []) if e.get('type') == 'border_rect']
    if border_elems:
        content_max_col = max(e.get('end_col', e['col']) for e in border_elems)
        content_max_row = max(e.get('end_row', e['row']) for e in border_elems)
        grey_x = cx(content_max_col - 1 + col_shift)
        grey_y = cy(content_max_row - 1 + row_shift)
        grey_fill = (210, 210, 210)
        if grey_x < img_w:
            draw.rectangle([(grey_x, 0), (img_w, img_h)], fill=grey_fill)
        if grey_y < img_h:
            right_limit = min(grey_x, img_w)
            draw.rectangle([(0, grey_y), (right_limit, img_h)], fill=grey_fill)

    # ラベル
    try:
        font = ImageFont.load_default(size=max(8, int(cell_h * 0.6)))
    except TypeError:
        font = ImageFont.load_default()
    label_color = (200, 0, 0)
    for c in range(1, max_c + 1, 10):
        lx = cx(c - 1 + col_shift) + cell_w / 2
        if 0 <= lx < img_w:
            draw.text((lx, 1), str(c), fill=label_color, font=font)
    for r in range(1, max_r + 1, 10):
        ly = cy(r - 1 + row_shift) + cell_h / 2
        if 0 <= ly < img_h:
            draw.text((1, ly), str(r), fill=label_color, font=font)

    img.save(output_path)
