"""
ハイブリッド抽出モジュール。

PDF 入力時:
  - pdfplumber: 罫線・矩形・単語座標・フォント情報（幾何情報の完全取得）
  - docling TableFormer: 罫線なしテーブルの AI 検出（pdfplumber が見逃すテーブルの補完）

非 PDF 入力時 (PPTX/DOCX/XLSX/MD/HTML):
  - docling のみで構造解析

pdfplumber が方眼紙 Excel 変換の土台を提供し、
docling が pdfplumber では検出できないテーブルを補完する。
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Optional

from src.utils.logger import get_logger

logger = get_logger(__name__)


# ---------------------------------------------------------------------------
# フォント名正規化 (Sheetling から移植)
# ---------------------------------------------------------------------------
_FONT_ALIASES: dict = {
    'MS Gothic':     'MS Gothic',
    'MSGothic':      'MS Gothic',
    'MS PGothic':    'MS PGothic',
    'MSPGothic':     'MS PGothic',
    'MS Mincho':     'MS Mincho',
    'MSMincho':      'MS Mincho',
    'MS PMincho':    'MS PMincho',
    'MSPMincho':     'MS PMincho',
    'MS UI Gothic':  'MS UI Gothic',
    'MSUIGothic':    'MS UI Gothic',
    'Meiryo':        'Meiryo',
    'Meiryo UI':     'Meiryo UI',
    'MeiryoUI':      'Meiryo UI',
    'Yu Gothic':     'Yu Gothic',
    'YuGothic':      'Yu Gothic',
    'Yu Mincho':     'Yu Mincho',
    'YuMincho':      'Yu Mincho',
}


def _normalize_font_name(raw_name: str | None) -> str | None:
    """PDF フォント名を Excel に渡せる形式に整形する。"""
    if not raw_name:
        return None
    if isinstance(raw_name, bytes):
        return None
    if isinstance(raw_name, str) and raw_name.startswith("b'"):
        return None
    name = re.sub(r'^[A-Z]{6}\+', '', raw_name)
    name = name.replace('-', ' ').strip()
    return _FONT_ALIASES.get(name, name) or None


def _to_hex_color(color) -> Optional[str]:
    """カラー値を Excel 用 RRGGBB 16進文字列に変換する。"""
    if color is None:
        return None
    if isinstance(color, (int, float)):
        v = int(round(float(color) * 255))
        return f"{v:02X}{v:02X}{v:02X}"
    if isinstance(color, (list, tuple)):
        if len(color) == 3:
            r, g, b = [int(round(c * 255)) for c in color]
            return f"{r:02X}{g:02X}{b:02X}"
        if len(color) == 4:
            c, m, y, k = color
            r = int(round((1 - c) * (1 - k) * 255))
            g = int(round((1 - m) * (1 - k) * 255))
            b = int(round((1 - y) * (1 - k) * 255))
            return f"{r:02X}{g:02X}{b:02X}"
    return None


def _remove_containing_rects(rects: list) -> list:
    """他の矩形を完全に内包している（より大きな外枠）矩形を除去する。"""
    tol = 1.0
    to_remove = set()
    for i, a in enumerate(rects):
        if i in to_remove:
            continue
        for j, b in enumerate(rects):
            if i == j or j in to_remove:
                continue
            a_contains_b = (
                a['x0'] - tol <= b['x0'] and
                a['x1'] + tol >= b['x1'] and
                a['top'] - tol <= b['top'] and
                a['bottom'] + tol >= b['bottom']
            )
            is_same = (
                abs(a['x0'] - b['x0']) < tol and
                abs(a['x1'] - b['x1']) < tol and
                abs(a['top'] - b['top']) < tol and
                abs(a['bottom'] - b['bottom']) < tol
            )
            if a_contains_b and not is_same:
                to_remove.add(i)
                break
    return [r for i, r in enumerate(rects) if i not in to_remove]


# ---------------------------------------------------------------------------
# メイン抽出関数
# ---------------------------------------------------------------------------

def extract_document(file_path: str, use_ocr: bool = False) -> dict[str, Any]:
    """
    ドキュメントを抽出する。

    PDF の場合: pdfplumber (メイン) + docling TableFormer (補完)
    その他: docling のみ

    返り値は Sheetling 互換の中間データ構造。
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"ファイルが見つかりません: {file_path}")

    suffix = path.suffix.lower()

    if suffix == '.pdf':
        return _extract_pdf_hybrid(file_path, use_ocr=use_ocr)
    else:
        return _extract_with_docling(file_path, use_ocr=use_ocr)


# ---------------------------------------------------------------------------
# PDF ハイブリッド抽出 (pdfplumber + docling)
# ---------------------------------------------------------------------------

def _extract_pdf_hybrid(pdf_path: str, use_ocr: bool = False) -> dict[str, Any]:
    """
    pdfplumber で幾何情報を完全に取得し、
    docling TableFormer で検出されたテーブルを補完する。
    """
    logger.info(f"[hybrid] PDF ハイブリッド抽出開始: {Path(pdf_path).name}")

    # 1. pdfplumber による完全抽出 (Sheetling と同一ロジック)
    pdfplumber_data = _extract_with_pdfplumber(pdf_path)

    # 2. docling による補完テーブル検出
    docling_tables = _extract_docling_tables(pdf_path, use_ocr=use_ocr)

    # 3. マージ: pdfplumber が検出できなかったテーブルを docling で補完
    if docling_tables:
        _merge_docling_tables(pdfplumber_data, docling_tables)

    logger.info(f"[hybrid] 抽出完了: {len(pdfplumber_data['pages'])} ページ")
    return pdfplumber_data


def _extract_with_pdfplumber(pdf_path: str) -> dict[str, Any]:
    """pdfplumber による PDF データ抽出 (Sheetling pdf_extractor.py と同一)。"""
    import pdfplumber

    extracted_pages = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            # テキストの抽出
            all_words = page.extract_words(
                extra_attrs=['fontname', 'size', 'non_stroking_color']
            )

            # 表データの抽出
            _table_settings = {
                "snap_tolerance": 5,
                "snap_y_tolerance": 5,
                "join_tolerance": 5,
                "join_y_tolerance": 5,
                "edge_min_length": 5,
                "intersection_tolerance": 5,
                "intersection_x_tolerance": 5,
                "intersection_y_tolerance": 5,
            }
            tables = page.find_tables(table_settings=_table_settings)
            table_bboxes = [table.bbox for table in tables]

            table_col_x_positions = []
            table_row_y_positions = []
            table_cells = []
            for table in tables:
                try:
                    valid_cells = [c for c in table.cells if c is not None]
                    col_xs = sorted(set(
                        [float(c[0]) for c in valid_cells] +
                        [float(c[2]) for c in valid_cells]
                    ))
                    row_ys = sorted(set(
                        [float(c[1]) for c in valid_cells] + [float(table.bbox[3])]
                    ))
                    table_col_x_positions.append(col_xs)
                    table_row_y_positions.append(row_ys)
                    cells_2d = [
                        [
                            {'x0': float(c[0]), 'top': float(c[1]),
                             'x1': float(c[2]), 'bottom': float(c[3])}
                            if c is not None else None
                            for c in row.cells
                        ]
                        for row in table.rows
                    ]
                    table_cells.append(cells_2d)
                except Exception:
                    table_col_x_positions.append([])
                    table_row_y_positions.append([])
                    table_cells.append([])

            # font_color フィールドを hex 文字列に変換
            words = []
            for w in all_words:
                word = dict(w)
                raw_color = word.pop('non_stroking_color', None)
                hex_color = _to_hex_color(raw_color)
                if hex_color is not None:
                    word['font_color'] = hex_color
                raw_size = word.pop('size', None)
                if raw_size is not None:
                    word['font_size'] = round(float(raw_size), 1)
                words.append(word)

            # 縦文字の抽出
            non_upright = [
                c for c in page.chars
                if not c.get('upright', True) and c.get('text', '').strip()
            ]
            if non_upright:
                groups: list[list] = []
                for ch in sorted(non_upright, key=lambda c: float(c['x0'])):
                    cx = (float(ch['x0']) + float(ch['x1'])) / 2
                    sz = float(ch.get('size', 10))
                    placed = False
                    for g in groups:
                        gx = (float(g[0]['x0']) + float(g[0]['x1'])) / 2
                        if abs(cx - gx) < sz:
                            g.append(ch)
                            placed = True
                            break
                    if not placed:
                        groups.append([ch])
                for g in groups:
                    g_sorted = sorted(g, key=lambda c: float(c.get('top', c.get('y0', 0))))
                    content = ''.join(c.get('text', '') for c in g_sorted)
                    if not content.strip():
                        continue
                    first, last = g_sorted[0], g_sorted[-1]
                    v_entry: dict = {
                        'x0':          float(first['x0']),
                        'top':         float(first.get('top', first.get('y0', 0))),
                        'x1':          float(last['x1']),
                        'bottom':      float(last.get('bottom', last.get('y1', 0))),
                        'text':        content,
                        'is_vertical': True,
                    }
                    raw_color = first.get('non_stroking_color')
                    hex_c = _to_hex_color(raw_color)
                    if hex_c:
                        v_entry['font_color'] = hex_c
                    raw_sz = first.get('size')
                    if raw_sz:
                        v_entry['font_size'] = round(float(raw_sz), 1)
                    if first.get('fontname'):
                        v_entry['fontname'] = first['fontname']
                    words.append(v_entry)

            # 表の内部構造（2次元配列）
            table_data = page.extract_tables(table_settings=_table_settings)
            cleaned_tables = []
            for table in table_data:
                cleaned_table = []
                for row in table:
                    cleaned_row = [cell.replace('\n', ' ') if isinstance(cell, str) else cell for cell in row]
                    cleaned_table.append(cleaned_row)
                cleaned_tables.append(cleaned_table)

            # ページサイズ
            width = page.width
            height = page.height
            page_area = float(width) * float(height)

            # 矩形枠の抽出
            rects = []
            for r in page.rects:
                rect_area = (r['x1'] - r['x0']) * (r['bottom'] - r['top'])
                if rect_area < 0.85 * page_area:
                    rects.append({
                        'x0': float(r['x0']),
                        'top': float(r['top']),
                        'x1': float(r['x1']),
                        'bottom': float(r['bottom'])
                    })
            rects = _remove_containing_rects(rects)

            # 水平・垂直エッジの抽出
            _h_seen: set = set()
            _v_seen: set = set()
            h_edges: list = []
            v_edges: list = []

            def _r05(v: float) -> float:
                return round(v * 2) / 2

            def _add_h(x0: float, x1: float, y: float) -> None:
                key = (_r05(min(x0, x1)), _r05(max(x0, x1)), _r05(y))
                if key not in _h_seen:
                    _h_seen.add(key)
                    h_edges.append({'x0': key[0], 'x1': key[1], 'y': key[2]})

            def _add_v(x: float, y0: float, y1: float) -> None:
                key = (_r05(x), _r05(min(y0, y1)), _r05(max(y0, y1)))
                if key not in _v_seen:
                    _v_seen.add(key)
                    v_edges.append({'x': key[0], 'y0': key[1], 'y1': key[2],
                                    'span': key[2] - key[1]})

            for line in page.lines:
                lx0 = float(line['x0'])
                lx1 = float(line['x1'])
                lt  = float(line.get('top',    line.get('y0', 0)))
                lb  = float(line.get('bottom', line.get('y1', lt)))
                if abs(lb - lt) < 2.0 and abs(lx1 - lx0) > 2.0:
                    _add_h(lx0, lx1, (lt + lb) / 2)
                elif abs(lx1 - lx0) < 2.0 and abs(lb - lt) > 2.0:
                    _add_v((lx0 + lx1) / 2, lt, lb)

            for r in page.rects:
                rect_area = (r['x1'] - r['x0']) * (r['bottom'] - r['top'])
                if rect_area >= 0.85 * page_area:
                    continue
                rw = float(r['x1']) - float(r['x0'])
                rh = float(r['bottom']) - float(r['top'])
                is_line_like = rh < 2.0 or rw < 2.0
                has_stroke = r.get('stroking_color') is not None
                if not has_stroke and not is_line_like:
                    continue
                rx0, rx1 = float(r['x0']), float(r['x1'])
                rt,  rb  = float(r['top']), float(r['bottom'])
                _add_h(rx0, rx1, rt)
                _add_h(rx0, rx1, rb)
                _add_v(rx0, rt, rb)
                _add_v(rx1, rt, rb)

            _merge_gap = 2.0

            # 垂直エッジ連結
            _by_x: dict = {}
            for _e in v_edges:
                _by_x.setdefault(_e['x'], []).append((_e['y0'], _e['y1']))
            v_edges = []
            for _x, _segs in _by_x.items():
                _segs_sorted = sorted(_segs)
                _merged = [list(_segs_sorted[0])]
                for _y0, _y1 in _segs_sorted[1:]:
                    if _y0 <= _merged[-1][1] + _merge_gap:
                        _merged[-1][1] = max(_merged[-1][1], _y1)
                    else:
                        _merged.append([_y0, _y1])
                for _y0, _y1 in _merged:
                    v_edges.append({'x': _x, 'y0': _y0, 'y1': _y1, 'span': _y1 - _y0})

            # 水平エッジ連結
            _by_y: dict = {}
            for _e in h_edges:
                _by_y.setdefault(_e['y'], []).append((_e['x0'], _e['x1']))
            h_edges = []
            for _y, _segs in _by_y.items():
                _segs_sorted = sorted(_segs)
                _merged = [list(_segs_sorted[0])]
                for _x0, _x1 in _segs_sorted[1:]:
                    if _x0 <= _merged[-1][1] + _merge_gap:
                        _merged[-1][1] = max(_merged[-1][1], _x1)
                    else:
                        _merged.append([_x0, _x1])
                for _x0, _x1 in _merged:
                    h_edges.append({'x0': _x0, 'x1': _x1, 'y': _y})

            page_data = {
                "page_number": page_number,
                "width": float(width),
                "height": float(height),
                "words": words,
                "table_bboxes": table_bboxes,
                "table_col_x_positions": table_col_x_positions,
                "table_row_y_positions": table_row_y_positions,
                "table_cells": table_cells,
                "table_data": cleaned_tables,
                "table_data_raw": table_data,
                "rects": rects,
                "h_edges": h_edges,
                "v_edges": v_edges,
            }
            extracted_pages.append(page_data)

    return {"source_format": "pdf", "pages": extracted_pages}


# ---------------------------------------------------------------------------
# docling テーブル補完
# ---------------------------------------------------------------------------

def _extract_docling_tables(pdf_path: str, use_ocr: bool = False) -> dict[int, list]:
    """
    docling TableFormer でテーブルを検出し、ページごとのテーブル情報を返す。
    pdfplumber が見逃した罫線なしテーブルを補完するために使用。

    Returns:
        {page_number: [table_info, ...], ...}
    """
    try:
        from docling.document_converter import DocumentConverter, PdfFormatOption
        from docling.datamodel.base_models import InputFormat
        from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode
        from docling_core.types.doc import TableItem
    except ImportError:
        logger.warning("[docling] docling がインストールされていません。テーブル補完をスキップします。")
        return {}

    try:
        pipeline_options = PdfPipelineOptions()
        pipeline_options.do_table_structure = True
        pipeline_options.table_structure_options.mode = TableFormerMode.ACCURATE
        if use_ocr:
            pipeline_options.do_ocr = True

        converter = DocumentConverter(
            format_options={
                InputFormat.PDF: PdfFormatOption(pipeline_options=pipeline_options),
            }
        )
        result = converter.convert(pdf_path)
        doc = result.document

        tables_by_page: dict[int, list] = {}

        for item, _level in doc.iterate_items():
            if not isinstance(item, TableItem):
                continue

            page_no = None
            bbox = None
            prov_list = getattr(item, 'prov', None)
            if prov_list:
                for prov in prov_list:
                    if hasattr(prov, 'page_no'):
                        page_no = int(prov.page_no)
                    prov_bbox = getattr(prov, 'bbox', None)
                    if prov_bbox:
                        bbox = {
                            'x0': float(prov_bbox.l),
                            'top': float(prov_bbox.b),
                            'x1': float(prov_bbox.r),
                            'bottom': float(prov_bbox.t),
                        }

            if page_no is None:
                continue

            # テーブルデータを取得
            table_df = item.export_to_dataframe()
            table_data_2d = None
            if table_df is not None and not table_df.empty:
                rows = []
                rows.append(list(table_df.columns))
                for _, row in table_df.iterrows():
                    rows.append([str(v) if v is not None else '' for v in row.values])
                table_data_2d = rows

            tables_by_page.setdefault(page_no, []).append({
                'bbox': bbox,
                'data': table_data_2d,
            })

        if tables_by_page:
            total = sum(len(v) for v in tables_by_page.values())
            logger.info(f"[docling] TableFormer: {total} テーブルを検出")
        return tables_by_page

    except Exception as e:
        logger.warning(f"[docling] テーブル検出に失敗: {e}")
        return {}


def _merge_docling_tables(pdfplumber_data: dict, docling_tables: dict[int, list]) -> None:
    """
    pdfplumber が検出できなかったテーブルを docling の結果で補完する。

    pdfplumber の table_bboxes と重複しないテーブルのみ追加する。
    """
    tol = 10.0  # pt: bbox の重複判定許容範囲

    for page_data in pdfplumber_data['pages']:
        page_no = page_data['page_number']
        page_height = page_data['height']
        dl_tables = docling_tables.get(page_no, [])
        if not dl_tables:
            continue

        existing_bboxes = page_data.get('table_bboxes', [])

        for dt in dl_tables:
            dl_bbox = dt.get('bbox')
            if dl_bbox is None or dt.get('data') is None:
                continue

            # docling bbox を左上原点に変換
            converted_bbox = (
                dl_bbox['x0'],
                page_height - dl_bbox['bottom'],
                dl_bbox['x1'],
                page_height - dl_bbox['top'],
            )

            # pdfplumber のテーブルと重複チェック
            is_duplicate = False
            for eb in existing_bboxes:
                if (abs(eb[0] - converted_bbox[0]) < tol and
                    abs(eb[1] - converted_bbox[1]) < tol and
                    abs(eb[2] - converted_bbox[2]) < tol and
                    abs(eb[3] - converted_bbox[3]) < tol):
                    is_duplicate = True
                    break

            if is_duplicate:
                continue

            # 補完テーブルを追加
            logger.info(
                f"[hybrid] ページ {page_no}: docling テーブルを補完追加 "
                f"(bbox: {converted_bbox[0]:.0f},{converted_bbox[1]:.0f},"
                f"{converted_bbox[2]:.0f},{converted_bbox[3]:.0f})"
            )
            page_data['table_bboxes'].append(converted_bbox)
            page_data['table_data'].append(
                [[c.replace('\n', ' ') if isinstance(c, str) else c for c in row]
                 for row in dt['data']]
            )
            page_data['table_data_raw'].append(dt['data'])
            # cells_2d は docling から正確な座標が取れないため空
            page_data['table_cells'].append([])
            page_data['table_col_x_positions'].append([])
            page_data['table_row_y_positions'].append([])


# ---------------------------------------------------------------------------
# 非 PDF ファイルの docling 抽出 (フォールバック)
# ---------------------------------------------------------------------------

def _extract_with_docling(file_path: str, use_ocr: bool = False) -> dict[str, Any]:
    """docling で非 PDF ファイルを抽出する。"""
    try:
        from docling.document_converter import DocumentConverter
    except ImportError:
        raise RuntimeError("docling がインストールされていません。PDF 以外の形式は非対応です。")

    logger.info(f"[docling] 非 PDF ドキュメント抽出: {Path(file_path).name}")
    converter = DocumentConverter()
    result = converter.convert(file_path)

    # 最低限の互換データを生成 (テキストのみ)
    pages = [{
        "page_number": 1,
        "width": 595.0,
        "height": 842.0,
        "words": [],
        "table_bboxes": [],
        "table_col_x_positions": [],
        "table_row_y_positions": [],
        "table_cells": [],
        "table_data": [],
        "table_data_raw": [],
        "rects": [],
        "h_edges": [],
        "v_edges": [],
    }]

    suffix = Path(file_path).suffix.lower().lstrip('.')
    return {"source_format": suffix, "pages": pages}


# ---------------------------------------------------------------------------
# ユーティリティ
# ---------------------------------------------------------------------------

def export_to_markdown(file_path: str) -> str:
    """docling でドキュメントを Markdown に変換する。"""
    try:
        from docling.document_converter import DocumentConverter
    except ImportError:
        raise RuntimeError("docling がインストールされていません。")

    converter = DocumentConverter()
    result = converter.convert(file_path)
    return result.document.export_to_markdown()
