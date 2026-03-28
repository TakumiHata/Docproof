"""
Docproof メインパイプライン。

docling によるドキュメント変換 → 方眼紙 Excel 生成 → Gemini API 自動検証の
全自動ワークフローを実現する。

コマンド:
  auto:    ドキュメント → Excel 自動生成 (+ Gemini 視覚検証)
  correct: 修正指示を適用して Excel を再生成
  convert: docling ネイティブ変換 (Markdown / JSON 出力)
"""

from __future__ import annotations

import json
import re
from collections import defaultdict
from pathlib import Path

from src.parser.docling_extractor import extract_document, _normalize_font_name
from src.renderer.excel_renderer import render_layout_to_xlsx, generate_border_preview
from src.core.gemini_verifier import verify_all_pages
from src.templates.prompts import VISUAL_REVIEW_PROMPT, GRID_SIZES
from src.utils.logger import get_logger

logger = get_logger(__name__)


# ---------------------------------------------------------------------------
# ユーティリティ関数 (Sheetling から移植)
# ---------------------------------------------------------------------------

def _to_monotone(idxs: list, max_val: int) -> list:
    """重複した整数インデックスを +1 でずらして単調増加にする。"""
    result = []
    prev = 0
    for idx in idxs:
        idx = max(idx, prev + 1)
        result.append(min(idx, max_val))
        prev = result[-1]
    return result


def _has_japanese(text: str) -> bool:
    """文字列に日本語文字が含まれるか判定する。"""
    return any(
        '\u3040' <= c <= '\u30ff'
        or '\u4e00' <= c <= '\u9fff'
        or '\uff00' <= c <= '\uffef'
        for c in text
    )


def _join_word_texts(texts: list) -> str:
    """word テキストのリストを結合する。"""
    combined = ''.join(texts)
    if _has_japanese(combined):
        return combined
    return ' '.join(t for t in texts if t.strip())


def _split_by_horizontal_gap(words: list, gap_factor: float = 4.0) -> list:
    """水平方向のギャップでワードリストを分割する。"""
    if len(words) <= 1:
        return [words]
    sw = sorted(words, key=lambda w: float(w.get('x0', 0)))
    groups: list = [[sw[0]]]
    for w in sw[1:]:
        prev = groups[-1][-1]
        prev_x1 = float(prev.get('x1', prev.get('x0', 0)))
        curr_x0 = float(w.get('x0', 0))
        gap = curr_x0 - prev_x1
        avg_fs = (float(prev.get('font_size', prev.get('size', 10)))
                  + float(w.get('font_size', w.get('size', 10)))) / 2
        threshold = avg_fs * gap_factor
        if gap > threshold:
            groups.append([w])
        else:
            groups[-1].append(w)
    return groups


# ---------------------------------------------------------------------------
# グリッド座標計算 (Sheetling から移植)
# ---------------------------------------------------------------------------

def _compute_grid_coords(page: dict, max_rows: int, max_cols: int) -> None:
    """
    PDF座標をExcel行・列番号に直接変換し、各要素にインプレースで付与する。
    """
    grid_h = page['height'] / max_rows
    grid_w = page['width'] / max_cols

    def to_row(y: float) -> int:
        return max(1, min(max_rows, 1 + int(float(y) / grid_h)))

    def to_col(x: float) -> int:
        return max(1, min(max_cols, 1 + int(float(x) / grid_w)))

    page_h = float(page['height'])
    for w in page['words']:
        t = float(w.get('top', 0))
        if t < 0 or t > page_h:
            continue
        w['_row'] = to_row(t)
        w['_col'] = to_col(w['x0'])
        if w.get('is_vertical') and 'bottom' in w:
            w['_end_row'] = to_row(w['bottom'])

    # 極小矩形を除外（装飾要素・フォームアイコン等）
    _MIN_RECT_PT = 5.0  # 幅・高さがこれ未満の矩形は無視
    page['rects'] = [
        r for r in page.get('rects', [])
        if abs(r['x1'] - r['x0']) >= _MIN_RECT_PT and abs(r['bottom'] - r['top']) >= _MIN_RECT_PT
    ]

    # rects に行・列番号を付与
    for r in page.get('rects', []):
        r['_row'] = to_row(r['top'])
        r['_end_row'] = to_row(r['bottom']) + 1
        r['_col'] = to_col(r['x0'])
        r['_end_col'] = to_col(r['x1']) + 1

    # テーブル内に含まれる rects を除外
    tol = 3.0
    table_bboxes = page.get('table_bboxes', [])

    def is_inside_table(r: dict) -> bool:
        for bbox in table_bboxes:
            if (r['x0'] >= bbox[0] - tol and r['x1'] <= bbox[2] + tol and
                    r['top'] >= bbox[1] - tol and r['bottom'] <= bbox[3] + tol):
                return True
        return False

    page['rects'] = [r for r in page.get('rects', []) if not is_inside_table(r)]

    # テーブルの cells_2d から border_rect を生成
    table_border_rects = []
    for _cells_2d in page.get('table_cells', []):
        if not _cells_2d:
            continue
        for ri, row_cells in enumerate(_cells_2d):
            for ci, cb in enumerate(row_cells):
                if cb is None:
                    continue
                r = max(1, to_row(float(cb['top'])))
                er = max(r + 1, min(max_rows, to_row(float(cb['bottom']))))
                c = max(1, to_col(float(cb['x0'])))
                ec = max(c + 1, min(max_cols, to_col(float(cb['x1']))))
                table_border_rects.append({
                    '_row': r, '_end_row': er,
                    '_col': c, '_end_col': ec,
                    '_pdf_x0': float(cb['x0']), '_pdf_top': float(cb['top']),
                    '_pdf_x1': float(cb['x1']), '_pdf_bottom': float(cb['bottom']),
                    '_borders': {'top': True, 'bottom': True, 'left': True, 'right': True},
                })
    page['table_border_rects'] = table_border_rects

    # rects に _borders を付与
    for rect in page.get('rects', []):
        rect['_borders'] = {'top': True, 'bottom': True, 'left': True, 'right': True}

    # h_edges / v_edges をグリッド座標に変換して独立罫線として追加
    _MIN_EDGE_SPAN = 10.0  # pt: これ未満のエッジは装飾として無視

    # テーブル内のエッジは table_border_rects で処理済みなので除外する
    _tbl_bboxes = page.get('table_bboxes', [])
    _tbl_tol = 3.0

    def _is_table_outer_edge_h(x0: float, x1: float, y: float) -> bool:
        """水平エッジがテーブルの外枠上辺または下辺と一致するか判定。"""
        for bbox in _tbl_bboxes:
            if (abs(x0 - bbox[0]) < _tbl_tol and abs(x1 - bbox[2]) < _tbl_tol and
                    (abs(y - bbox[1]) < _tbl_tol or abs(y - bbox[3]) < _tbl_tol)):
                return True
        return False

    def _is_table_outer_edge_v(x: float, y0: float, y1: float) -> bool:
        """垂直エッジがテーブルの外枠左辺または右辺と一致するか判定。"""
        for bbox in _tbl_bboxes:
            if ((abs(x - bbox[0]) < _tbl_tol or abs(x - bbox[2]) < _tbl_tol) and
                    abs(y0 - bbox[1]) < _tbl_tol and abs(y1 - bbox[3]) < _tbl_tol):
                return True
        return False

    def _clip_to_tables_v(x: float, y0: float, y1: float) -> tuple[float, float]:
        """垂直エッジをテーブル境界でクリップ。テーブル内に入り込んだ部分を切る。"""
        for bbox in _tbl_bboxes:
            if not (bbox[0] - _tbl_tol <= x <= bbox[2] + _tbl_tol):
                continue
            # 上からテーブルに入る場合: y1 をテーブル上端でクリップ
            if y0 < bbox[1] - _tbl_tol and y1 > bbox[1] - _tbl_tol:
                y1 = bbox[1]
            # 下からテーブルから出る場合: y0 をテーブル下端でクリップ
            if y0 < bbox[3] + _tbl_tol and y1 > bbox[3] + _tbl_tol:
                y0 = bbox[3]
        return (y0, y1)

    def _clip_to_tables_h(y: float, x0: float, x1: float) -> tuple[float, float]:
        """水平エッジをテーブル境界でクリップ。"""
        for bbox in _tbl_bboxes:
            if not (bbox[1] - _tbl_tol <= y <= bbox[3] + _tbl_tol):
                continue
            if x0 < bbox[0] - _tbl_tol and x1 > bbox[0] - _tbl_tol:
                x1 = bbox[0]
            if x0 < bbox[2] + _tbl_tol and x1 > bbox[2] + _tbl_tol:
                x0 = bbox[2]
        return (x0, x1)

    # テーブル内部のセル境界座標を収集（飛び出しクリップ用）
    _tbl_internal_xs: dict[int, tuple[float, float]] = {}  # tbl_idx → (top, bottom)
    _tbl_cell_xs: set[float] = set()  # テーブル内部のX座標（外枠除く）
    for tbl_idx, bbox in enumerate(_tbl_bboxes):
        _tbl_internal_xs[tbl_idx] = (bbox[1], bbox[3])
        col_xs = page.get('table_col_x_positions', [])
        if tbl_idx < len(col_xs):
            for x in col_xs[tbl_idx]:
                # 外枠の左右辺でないもの
                if abs(x - bbox[0]) > _tbl_tol and abs(x - bbox[2]) > _tbl_tol:
                    _tbl_cell_xs.add(round(x * 2) / 2)

    def _clip_internal_v(x: float, y0: float, y1: float) -> tuple[float, float]:
        """テーブル内部のセル境界列にある垂直エッジを、テーブルの行範囲にクリップする。"""
        x_rounded = round(x * 2) / 2
        if x_rounded not in _tbl_cell_xs:
            return (y0, y1)
        # このX座標がどのテーブルに属するか
        for bbox in _tbl_bboxes:
            if not (bbox[0] - _tbl_tol <= x <= bbox[2] + _tbl_tol):
                continue
            # テーブルの上下範囲でクリップ
            clipped_y0 = max(y0, bbox[1] - 1.0)
            clipped_y1 = min(y1, bbox[3] + 1.0)
            return (clipped_y0, clipped_y1)
        return (y0, y1)

    edge_border_rects = []
    for he in page.get('h_edges', []):
        span = abs(he['x1'] - he['x0'])
        if span < _MIN_EDGE_SPAN:
            continue
        # テーブル外枠と一致する水平エッジは除外（table_border_rects で処理済み）
        if _is_table_outer_edge_h(he['x0'], he['x1'], he['y']):
            continue
        r = to_row(he['y'])
        c = to_col(he['x0'])
        ec = to_col(he['x1']) + 1
        edge_border_rects.append({
            '_row': r, '_end_row': r + 1,
            '_col': c, '_end_col': ec,
            '_borders': {'top': True, 'bottom': False, 'left': False, 'right': False},
        })
    for ve in page.get('v_edges', []):
        span = abs(ve['y1'] - ve['y0'])
        if span < _MIN_EDGE_SPAN:
            continue
        # テーブル外枠と一致する垂直エッジは除外（table_border_rects で処理済み）
        if _is_table_outer_edge_v(ve['x'], ve['y0'], ve['y1']):
            continue
        # テーブル内部セル境界の垂直エッジをテーブル行範囲にクリップ
        # テーブル内部セル境界→テーブル行範囲にクリップ、その後テーブル外周でもクリップ
        cy0, cy1 = _clip_internal_v(ve['x'], ve['y0'], ve['y1'])
        if cy1 - cy0 < _MIN_EDGE_SPAN:
            continue
        cy0, cy1 = _clip_to_tables_v(ve['x'], cy0, cy1)
        if cy1 - cy0 < _MIN_EDGE_SPAN:
            continue
        c = to_col(ve['x'])
        r = to_row(cy0)
        er = to_row(cy1) + 1
        edge_border_rects.append({
            '_row': r, '_end_row': er,
            '_col': c, '_end_col': c + 1,
            '_borders': {'top': False, 'bottom': False, 'left': True, 'right': False},
        })
    page['edge_border_rects'] = edge_border_rects


# ---------------------------------------------------------------------------
# レイアウト JSON 生成 (Sheetling _auto_generate_layout から移植)
# ---------------------------------------------------------------------------

def _auto_generate_layout(extracted_data: dict, grid_params: dict) -> str:
    """extracted_data から直接レイアウトJSONを生成する。"""
    max_rows = grid_params['max_rows']
    max_cols = grid_params['max_cols']

    def _is_near_duplicate(seen: list, r: int, er: int, c: int, ec: int, tol: int = 1) -> bool:
        for (sr, ser, sc, sec) in seen:
            if (abs(sr - r) <= tol and abs(ser - er) <= tol and
                    abs(sc - c) <= tol and abs(sec - ec) <= tol):
                return True
        return False

    layout = []
    for page in extracted_data.get('pages', []):
        elements = []
        seen_border_rects: list = []
        grid_w = float(page['width']) / max_cols

        # table_border_rects → border_rect 要素
        for tbr in page.get('table_border_rects', []):
            r = min(tbr['_row'], max_rows)
            er = min(tbr['_end_row'], max_rows)
            c = min(tbr['_col'], max_cols)
            ec = min(tbr['_end_col'], max_cols)
            if r > er: r, er = er, r
            if c > ec: c, ec = ec, c
            if r == er and c == ec:
                continue
            if _is_near_duplicate(seen_border_rects, r, er, c, ec):
                continue
            seen_border_rects.append((r, er, c, ec))
            elements.append({
                'type': 'border_rect',
                'row': r, 'end_row': er,
                'col': c, 'end_col': ec,
                'borders': tbr.get('_borders', {'top': True, 'bottom': True, 'left': True, 'right': True}),
            })

        # rects → border_rect 要素
        for rect in page.get('rects', []):
            if '_row' not in rect:
                continue
            r = min(rect['_row'], max_rows)
            er = min(rect['_end_row'], max_rows)
            c = min(rect['_col'], max_cols)
            ec = min(rect['_end_col'], max_cols)
            if r > er: r, er = er, r
            if c > ec: c, ec = ec, c

            if r == er and c != ec:
                key = (r, r + 1, c, ec)
                if _is_near_duplicate(seen_border_rects, *key):
                    continue
                seen_border_rects.append(key)
                elements.append({
                    'type': 'border_rect',
                    'row': r, 'end_row': r + 1,
                    'col': c, 'end_col': ec,
                    'borders': {'top': True, 'bottom': False, 'left': False, 'right': False},
                })
                continue

            if c == ec and r != er:
                key = (r, er, c, c + 1)
                if _is_near_duplicate(seen_border_rects, *key):
                    continue
                seen_border_rects.append(key)
                elements.append({
                    'type': 'border_rect',
                    'row': r, 'end_row': er,
                    'col': c, 'end_col': c + 1,
                    'borders': {'top': False, 'bottom': False, 'left': True, 'right': False},
                })
                continue

            if r == er and c == ec:
                continue
            if _is_near_duplicate(seen_border_rects, r, er, c, ec):
                continue
            seen_border_rects.append((r, er, c, ec))
            elements.append({
                'type': 'border_rect',
                'row': r, 'end_row': er,
                'col': c, 'end_col': ec,
                'borders': {'top': True, 'bottom': True, 'left': True, 'right': True},
            })

        # edge_border_rects (h_edges / v_edges から生成) → border_rect 要素
        for ebr in page.get('edge_border_rects', []):
            r = min(ebr['_row'], max_rows)
            er = min(ebr['_end_row'], max_rows)
            c = min(ebr['_col'], max_cols)
            ec = min(ebr['_end_col'], max_cols)
            if r > er: r, er = er, r
            if c > ec: c, ec = ec, c
            if r == er and c == ec:
                continue
            if _is_near_duplicate(seen_border_rects, r, er, c, ec):
                continue
            seen_border_rects.append((r, er, c, ec))
            elements.append({
                'type': 'border_rect',
                'row': r, 'end_row': er,
                'col': c, 'end_col': ec,
                'borders': ebr.get('_borders', {'top': True, 'bottom': False, 'left': False, 'right': False}),
            })

        # words → text 要素
        _tol = 2.0
        _table_bboxes = page.get('table_bboxes', [])

        _table_cell_bboxes: list = []
        _table_data_src = page.get('table_data_raw') or page.get('table_data', [])
        for _td, _cells_2d in zip(
            _table_data_src,
            page.get('table_cells', []),
        ):
            if not _td or not _cells_2d:
                continue
            for _ri, _trow in enumerate(_td):
                for _ci, _cell_content in enumerate(_trow):
                    if _cell_content is None:
                        continue
                    if (_cells_2d and _ri < len(_cells_2d)
                            and _ci < len(_cells_2d[_ri])
                            and _cells_2d[_ri][_ci] is not None):
                        cb = _cells_2d[_ri][_ci]
                        _table_cell_bboxes.append(
                            (float(cb['x0']), float(cb['top']),
                             float(cb['x1']), float(cb['bottom']))
                        )

        def _in_table(w: dict) -> bool:
            wx = float(w.get('x0', 0))
            wy = float(w.get('top', 0))
            in_any_table = False
            for _bbox in _table_bboxes:
                if (_bbox[0] - _tol <= wx <= _bbox[2] + _tol and
                        _bbox[1] - _tol <= wy <= _bbox[3] + _tol):
                    in_any_table = True
                    break
            if not in_any_table:
                return False
            for cb in _table_cell_bboxes:
                if (cb[0] - _tol <= wx <= cb[2] + _tol and
                        cb[1] - _tol <= wy <= cb[3] + _tol):
                    return True
            return False

        groups: dict = {}
        for w in page.get('words', []):
            if '_row' not in w or '_col' not in w:
                continue
            if _in_table(w):
                continue
            key = (w['_row'], w['_col'])
            groups.setdefault(key, []).append(w)

        seen_text: set = set()
        for (row, col), words in sorted(groups.items()):
            # 重複ワード除去
            _seen_w: set = set()
            _deduped: list = []
            for _w in words:
                _wk = (_w.get('text', ''),
                       round(float(_w.get('top', 0)) * 2) / 2,
                       round(float(_w.get('x0', 0)) * 2) / 2)
                if _wk not in _seen_w:
                    _seen_w.add(_wk)
                    _deduped.append(_w)
            words = _deduped
            sw = sorted(words, key=lambda w: float(w.get('top', 0)))

            # 視覚行分割
            _INLINE_LINE_GAP = 1.0
            vis_lines: list = [[sw[0]]]
            for _w in sw[1:]:
                prev_b = float(vis_lines[-1][-1].get('bottom', vis_lines[-1][-1]['top']))
                this_t = float(_w.get('top', 0))
                if this_t - prev_b > _INLINE_LINE_GAP:
                    vis_lines.append([_w])
                else:
                    vis_lines[-1].append(_w)

            row_c = min(row, max_rows)
            col_c = min(col, max_cols)

            if len(vis_lines) > 1:
                prev_row_c = row_c - 1
                for _line in vis_lines:
                    _h_groups = _split_by_horizontal_gap(_line)
                    _word_row = _line[0].get('_row', row_c)
                    _line_row_c = min(max_rows, max(prev_row_c + 1, _word_row))
                    for _hg in _h_groups:
                        _line_content = _join_word_texts([_w.get('text', '') for _w in _hg])
                        _stripped = _line_content.strip()
                        if not _stripped or (len(_stripped) == 1 and _stripped in '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~'):
                            continue
                        _hg_col = _hg[0].get('_col', col_c)
                        _hg_col_c = min(_hg_col, max_cols)
                        _pos = (_line_row_c, _hg_col_c)
                        if _pos in seen_text:
                            continue
                        seen_text.add(_pos)
                        first = _hg[0]
                        last = _hg[-1]
                        _hg_end_col = max(_hg_col_c + 1, min(max_cols, 1 + int(float(last.get('x1', last.get('x0', 0))) / grid_w)))
                        _elem: dict = {
                            'type': 'text',
                            'content': _line_content,
                            'row': _line_row_c,
                            'col': _hg_col_c,
                            'end_col': _hg_end_col,
                        }
                        if first.get('font_color') and first['font_color'] != '000000':
                            _elem['font_color'] = first['font_color']
                        if first.get('font_size'):
                            _elem['font_size'] = first['font_size']
                        _fn = _normalize_font_name(first.get('fontname', ''))
                        if _fn:
                            _elem['font_name'] = _fn
                        elements.append(_elem)
                    prev_row_c = _line_row_c
                continue

            h_groups = _split_by_horizontal_gap(words)
            for hg in h_groups:
                content = _join_word_texts([w.get('text', '') for w in hg])
                stripped = content.strip()
                if not stripped or (len(stripped) == 1 and stripped in '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~'):
                    continue
                hg_col = hg[0].get('_col', col_c)
                hg_col_c = min(hg_col, max_cols)
                pos = (row_c, hg_col_c)
                if pos in seen_text:
                    continue
                seen_text.add(pos)
                first = hg[0]
                last_w = hg[-1]
                hg_end_col = max(hg_col_c + 1, min(max_cols, 1 + int(float(last_w.get('x1', last_w.get('x0', 0))) / grid_w)))
                elem: dict = {
                    'type': 'text',
                    'content': content,
                    'row': row_c,
                    'col': hg_col_c,
                    'end_col': hg_end_col,
                }
                if first.get('font_color') and first['font_color'] != '000000':
                    elem['font_color'] = first['font_color']
                if first.get('font_size'):
                    elem['font_size'] = first['font_size']
                font_name = _normalize_font_name(first.get('fontname', ''))
                if font_name:
                    elem['font_name'] = font_name
                if first.get('is_vertical'):
                    elem['is_vertical'] = True
                    if '_end_row' in first:
                        elem['end_row'] = min(first['_end_row'], max_rows)
                    elem['end_col'] = min(hg_col_c + 1, max_cols)
                elements.append(elem)

        # テーブル内テキストを 2D 配列から生成
        for tbl_elem in _table_text_elements_from_2d(page, grid_params):
            pos = (tbl_elem['row'], tbl_elem['col'])
            if pos not in seen_text:
                seen_text.add(pos)
                elements.append(tbl_elem)

        layout.append({'page_number': page['page_number'], 'elements': elements})

    return json.dumps(layout, ensure_ascii=False)


def _table_text_elements_from_2d(page: dict, grid_params: dict) -> list:
    """テーブルの 2D 配列からテキスト要素を生成する。"""
    max_rows = grid_params['max_rows']
    max_cols = grid_params['max_cols']

    grid_h = float(page['height']) / max_rows
    grid_w = float(page['width']) / max_cols

    def to_row(y: float) -> int:
        return max(1, min(max_rows, 1 + int(float(y) / grid_h)))

    def to_col(x: float) -> int:
        return max(1, min(max_cols, 1 + int(float(x) / grid_w)))

    row_shift = page.get('_row_shift', 0)
    col_shift = page.get('_col_shift', 0)

    elements: list = []
    _used_word_ids: set = set()
    _table_data_src = page.get('table_data_raw') or page.get('table_data', [])

    for table_data, col_xs, row_ys, cells_2d in zip(
        _table_data_src,
        page.get('table_col_x_positions', []),
        page.get('table_row_y_positions', []),
        page.get('table_cells', []),
    ):
        if not table_data or not col_xs or not row_ys:
            continue

        num_rows = len(table_data)
        num_cols = len(table_data[0]) if table_data else 0

        for r_idx, trow in enumerate(table_data):
            if r_idx >= len(row_ys) - 1:
                continue

            for c_idx, cell_content in enumerate(trow):
                if cell_content is None:
                    continue

                raw = cell_content if isinstance(cell_content, str) else ''
                lines = [ln.strip() for ln in raw.split('\n') if ln.strip()]
                if not lines:
                    continue

                if c_idx >= len(col_xs) - 1:
                    continue

                cell_bbox = None
                if (cells_2d
                        and r_idx < len(cells_2d)
                        and c_idx < len(cells_2d[r_idx])):
                    cell_bbox = cells_2d[r_idx][c_idx]

                if cell_bbox is not None:
                    x0 = cell_bbox['x0']
                    x1 = cell_bbox['x1']
                    y0 = cell_bbox['top']
                    y1 = cell_bbox['bottom']
                else:
                    col_end_idx = c_idx + 1
                    while col_end_idx < num_cols and trow[col_end_idx] is None:
                        col_end_idx += 1
                    x0 = col_xs[c_idx]
                    x1 = col_xs[min(col_end_idx, len(col_xs) - 1)]
                    y0 = row_ys[r_idx]
                    y1 = row_ys[min(r_idx + 1, len(row_ys) - 1)]

                grid_row = max(1, to_row(y0) - row_shift)
                grid_col = max(1, to_col(x0) - col_shift)
                grid_end_col = max(grid_col + 1, min(max_cols, to_col(x1) - col_shift))

                # セル内 words を実座標ベースで検索
                cell_words: list = []
                for w in page.get('words', []):
                    if '_row' not in w:
                        continue
                    wid = id(w)
                    if wid in _used_word_ids:
                        continue
                    wx0 = float(w.get('x0', 0))
                    wy0 = float(w.get('top', 0))
                    if (x0 - 2.0 <= wx0 <= x1 + 2.0
                            and y0 - 2.0 <= wy0 <= y1 + 2.0):
                        cell_words.append(w)

                if cell_words:
                    for w in cell_words:
                        _used_word_ids.add(id(w))
                    cell_max_row = max(grid_row, to_row(y1) - row_shift - 1)
                    cell_word_rows: dict = {}
                    for w in cell_words:
                        wr_clipped = min(w['_row'], cell_max_row)
                        cell_word_rows.setdefault(wr_clipped, []).append(w)

                    for wr, wds in sorted(cell_word_rows.items()):
                        _VIS_GAP = 3.0
                        sw_cell = sorted(wds, key=lambda w: float(w.get('top', 0)))
                        vis_lines_cell: list = [[sw_cell[0]]]
                        for _cw in sw_cell[1:]:
                            prev_bottom = max(float(v.get('bottom', v.get('top', 0))) for v in vis_lines_cell[-1])
                            this_top = float(_cw.get('top', 0))
                            if this_top - prev_bottom > _VIS_GAP:
                                vis_lines_cell.append([_cw])
                            else:
                                vis_lines_cell[-1].append(_cw)

                        for vl_idx, vl_words in enumerate(vis_lines_cell):
                            vl_row = wr + vl_idx
                            h_groups = _split_by_horizontal_gap(
                                sorted(vl_words, key=lambda x: float(x.get('x0', 0)))
                            )
                            for hg in h_groups:
                                line_text = _join_word_texts(
                                    [w.get('text', '') for w in hg]
                                ).strip()
                                if not line_text:
                                    continue
                                hg_col = max(1, to_col(float(hg[0].get('x0', 0))) - col_shift)
                                hg_end_col = max(hg_col + 1, min(max_cols, to_col(float(hg[-1].get('x1', hg[-1].get('x0', 0)))) - col_shift))
                                first_w = hg[0]
                                te: dict = {
                                    'type': 'text',
                                    'content': line_text,
                                    'row': min(max_rows, vl_row),
                                    'col': hg_col,
                                    'end_col': hg_end_col,
                                }
                                if first_w.get('font_color') and first_w['font_color'] != '000000':
                                    te['font_color'] = first_w['font_color']
                                if first_w.get('font_size'):
                                    te['font_size'] = first_w['font_size']
                                _fn = _normalize_font_name(first_w.get('fontname', ''))
                                if _fn:
                                    te['font_name'] = _fn
                                elements.append(te)
                    continue

                # フォールバック: 2D テキスト分散配置
                grid_end_row = max(grid_row, to_row(y1) - row_shift - 1)
                for line_idx, line in enumerate(lines):
                    line_row = grid_row + line_idx
                    if line_row > grid_end_row:
                        break
                    elements.append({
                        'type': 'text',
                        'content': line,
                        'row': min(max_rows, line_row),
                        'col': grid_col,
                        'end_col': grid_end_col,
                    })

    return elements


# ---------------------------------------------------------------------------
# 欠落テキスト補完 (Sheetling _fill_missing_text から移植)
# ---------------------------------------------------------------------------

def _fill_missing_text(layout_json_str: str, extracted_data: dict, grid_params: dict | None = None) -> str:
    """LLM/auto が見落とした word を補完する。"""
    try:
        layout = json.loads(layout_json_str)
    except (json.JSONDecodeError, ValueError):
        return layout_json_str

    max_cols = grid_params['max_cols'] if grid_params else 62

    total_added = 0
    for page_layout in layout:
        page_num = page_layout.get('page_number', 1)
        page_data = next(
            (p for p in extracted_data['pages'] if p['page_number'] == page_num),
            None,
        )
        if not page_data:
            continue

        existing: set = set()
        for elem in page_layout.get('elements', []):
            if elem.get('type') == 'text' and 'row' in elem and 'col' in elem:
                existing.add((elem['row'], elem['col']))

        _tol_f = 2.0
        _tbboxes = page_data.get('table_bboxes', [])

        _tcell_bboxes: list = []
        _td_src = page_data.get('table_data_raw') or page_data.get('table_data', [])
        for _td, _c2d in zip(_td_src, page_data.get('table_cells', [])):
            if not _td or not _c2d:
                continue
            for _ri, _trow in enumerate(_td):
                for _ci, _cc in enumerate(_trow):
                    if _cc is None:
                        continue
                    if (_c2d and _ri < len(_c2d)
                            and _ci < len(_c2d[_ri])
                            and _c2d[_ri][_ci] is not None):
                        _cb = _c2d[_ri][_ci]
                        _tcell_bboxes.append(
                            (float(_cb['x0']), float(_cb['top']),
                             float(_cb['x1']), float(_cb['bottom']))
                        )

        def _in_tbl(w: dict) -> bool:
            wx = float(w.get('x0', 0))
            wy = float(w.get('top', 0))
            in_any = False
            for _b in _tbboxes:
                if (_b[0] - _tol_f <= wx <= _b[2] + _tol_f and
                        _b[1] - _tol_f <= wy <= _b[3] + _tol_f):
                    in_any = True
                    break
            if not in_any:
                return False
            for _cb in _tcell_bboxes:
                if (_cb[0] - _tol_f <= wx <= _cb[2] + _tol_f and
                        _cb[1] - _tol_f <= wy <= _cb[3] + _tol_f):
                    return True
            return False

        groups: dict = {}
        for w in page_data.get('words', []):
            if '_row' not in w or '_col' not in w:
                continue
            if _in_tbl(w):
                continue
            key = (w['_row'], w['_col'])
            groups.setdefault(key, []).append(w)

        added = []
        for (row, col), words in sorted(groups.items()):
            h_groups = _split_by_horizontal_gap(words)
            for hg in h_groups:
                hg_col = hg[0].get('_col', col)
                if (row, hg_col) in existing:
                    continue
                content = _join_word_texts([w.get('text', '') for w in hg])
                stripped = content.strip()
                if not stripped or (len(stripped) == 1 and stripped in '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~'):
                    continue
                last_w = hg[-1]
                if grid_params:
                    _grid_w = float(page_data['width']) / grid_params['max_cols']
                    _max_cols = grid_params['max_cols']
                    hg_end = max(hg_col + 1, min(_max_cols, 1 + int(float(last_w.get('x1', last_w.get('x0', 0))) / _grid_w)))
                else:
                    hg_end = hg_col + len(content)
                elem: dict = {
                    'type': 'text',
                    'content': content,
                    'row': row,
                    'col': hg_col,
                    'end_col': hg_end,
                }
                first = hg[0]
                if first.get('font_color') and first['font_color'] != '000000':
                    elem['font_color'] = first['font_color']
                if first.get('font_size'):
                    elem['font_size'] = first['font_size']
                font_name = _normalize_font_name(first.get('fontname', ''))
                if font_name:
                    elem['font_name'] = font_name
                added.append(elem)

        if added:
            page_layout['elements'].extend(added)
            total_added += len(added)

    if total_added:
        logger.info(f"[fill_missing_text] {total_added} 個の欠落テキスト要素を補完しました")

    return json.dumps(layout, ensure_ascii=False)


# ---------------------------------------------------------------------------
# グリッドパラメータ設定 (Sheetling _setup_grid_params から移植)
# ---------------------------------------------------------------------------

def _setup_grid_params(first_page: dict, grid_size: str) -> dict:
    """用紙サイズ・向きを検出し、グリッドパラメータを設定する。"""
    page_w = float(first_page['width'])
    page_h = float(first_page['height'])
    max_dim_pt = max(page_w, page_h)
    is_a3 = max_dim_pt > 1000
    is_landscape = page_w > page_h

    ref_key = f"{grid_size}_a3" if is_a3 else grid_size
    ref = GRID_SIZES.get(ref_key, GRID_SIZES.get(grid_size, GRID_SIZES["fine"]))
    grid_params = dict(ref)
    grid_params['grid_size'] = grid_size
    grid_params['paper_size'] = 8 if is_a3 else 9
    grid_params['orientation'] = 'landscape' if is_landscape else 'portrait'

    if is_landscape:
        grid_params['max_cols'] = ref['max_cols_landscape']
        grid_params['max_rows'] = ref['max_rows_landscape']

    return grid_params


# ---------------------------------------------------------------------------
# メインパイプラインクラス
# ---------------------------------------------------------------------------

class DocproofPipeline:
    """ドキュメントから方眼紙 Excel を自動生成するパイプライン。"""

    def __init__(self, output_base_dir: str):
        self.output_base_dir = Path(output_base_dir)

    def auto_layout(
        self,
        file_path: str,
        in_base_dir: str = "data/in",
        grid_size: str = "fine",
        use_ocr: bool = False,
        gemini_verify: bool = True,
        gemini_model: str = "gemini-2.5-flash",
        gemini_max_iterations: int = 5,
    ) -> dict:
        """
        [全自動] ドキュメント → Excel 高精度自動生成パイプライン。

        1. docling でドキュメントを構造解析
        2. グリッドパラメータを自動設定 (A4/A3, 縦/横)
        3. 全要素にグリッド座標を付与
        4. レイアウト JSON を自動生成
        5. 欠落テキストを補完
        6. Excel を直接レンダリング
        7. (オプション) Gemini API で視覚検証・自動補正
        """
        logger.info(f"--- [auto] ドキュメント → Excel 自動生成: {Path(file_path).name} ({grid_size}) ---")
        path_obj = Path(file_path)
        doc_name = path_obj.stem

        try:
            rel_path = path_obj.parent.relative_to(Path(in_base_dir))
            out_dir = self.output_base_dir / rel_path
        except ValueError:
            out_dir = self.output_base_dir / doc_name

        out_dir.mkdir(parents=True, exist_ok=True)
        prompts_dir = out_dir / "prompts" / grid_size
        prompts_dir.mkdir(parents=True, exist_ok=True)

        layout_json_name = f"{doc_name}_{grid_size}_layout.json"
        grid_params_name = f"{doc_name}_{grid_size}_grid_params.json"

        # 1. ハイブリッド抽出 (pdfplumber + docling TableFormer)
        extracted_data = extract_document(file_path, use_ocr=use_ocr)

        # Markdown 出力 (docling ネイティブ, PDF のみ)
        if extracted_data.get('source_format') == 'pdf':
            try:
                from src.parser.docling_extractor import export_to_markdown
                md_text = export_to_markdown(file_path)
                md_path = out_dir / f"{doc_name}.md"
                md_path.write_text(md_text, encoding="utf-8")
                logger.info(f"  Markdown 出力: {md_path.name}")
            except Exception as e:
                logger.warning(f"  Markdown 出力に失敗: {e}")

        if not extracted_data['pages']:
            logger.warning("ページが見つかりません。処理を終了します。")
            return {}

        # 2. グリッドパラメータ設定
        first_page = extracted_data['pages'][0]
        grid_params = _setup_grid_params(first_page, grid_size)

        # 3. グリッド座標付与
        for page in extracted_data['pages']:
            _compute_grid_coords(page, grid_params['max_rows'], grid_params['max_cols'])

        # 4. 行・列シフト補正
        _page_shifts = {}
        for page in extracted_data['pages']:
            all_rows = (
                [w['_row'] for w in page['words'] if '_row' in w]
                + [r['_row'] for r in page.get('rects', []) if '_row' in r]
                + [tbr['_row'] for tbr in page.get('table_border_rects', [])]
                + [ebr['_row'] for ebr in page.get('edge_border_rects', [])]
            )
            row_shift = (min(all_rows) - 1) if all_rows else 0
            page['_row_shift'] = row_shift
            if row_shift > 0:
                for w in page['words']:
                    if '_row' in w:
                        w['_row'] -= row_shift
                        if '_end_row' in w:
                            w['_end_row'] -= row_shift
                for r in page.get('rects', []):
                    if '_row' in r:
                        r['_row'] -= row_shift
                        r['_end_row'] -= row_shift
                for tbr in page.get('table_border_rects', []):
                    tbr['_row'] -= row_shift
                    tbr['_end_row'] -= row_shift
                for ebr in page.get('edge_border_rects', []):
                    ebr['_row'] -= row_shift
                    ebr['_end_row'] -= row_shift

            all_cols = (
                [w['_col'] for w in page['words'] if '_col' in w]
                + [r['_col'] for r in page.get('rects', []) if '_col' in r]
                + [tbr['_col'] for tbr in page.get('table_border_rects', [])]
                + [ebr['_col'] for ebr in page.get('edge_border_rects', [])]
            )
            col_shift = (min(all_cols) - 1) if all_cols else 0
            page['_col_shift'] = col_shift
            if col_shift > 0:
                for w in page['words']:
                    if '_col' in w:
                        w['_col'] -= col_shift
                for r in page.get('rects', []):
                    if '_col' in r:
                        r['_col'] -= col_shift
                        r['_end_col'] -= col_shift
                for tbr in page.get('table_border_rects', []):
                    tbr['_col'] -= col_shift
                    tbr['_end_col'] -= col_shift
                for ebr in page.get('edge_border_rects', []):
                    ebr['_col'] -= col_shift
                    ebr['_end_col'] -= col_shift

            _page_shifts[page['page_number']] = {
                'row_shift': row_shift,
                'col_shift': col_shift,
            }

        # デバッグ用中間データ保存
        with open(out_dir / f"{doc_name}_extracted.json", "w", encoding="utf-8") as f:
            json.dump(extracted_data, f, indent=2, ensure_ascii=False, default=str)
        with open(out_dir / grid_params_name, "w", encoding="utf-8") as f:
            json.dump(grid_params, f, ensure_ascii=False)

        # 5. レイアウト JSON 生成 & テキスト補完
        layout_json_str = _auto_generate_layout(extracted_data, grid_params)
        filled_json_str = _fill_missing_text(layout_json_str, extracted_data, grid_params)
        layout_data = json.loads(filled_json_str)

        # レイアウト JSON 保存
        output_json_path = out_dir / layout_json_name
        with open(output_json_path, "w", encoding="utf-8") as f:
            f.write(filled_json_str)

        # 6. Excel レンダリング
        xlsx_path = out_dir / f"{doc_name}.xlsx"
        try:
            render_layout_to_xlsx(layout_data, grid_params, str(xlsx_path))
            logger.info(f"  Excel 生成完了: {xlsx_path.name}")
        except Exception as e:
            logger.error(f"  Excel 生成に失敗しました: {e}")
            raise

        # 7. ビジョンレビュー素材の生成 & Gemini 自動検証
        # PDF ページ画像の生成 (docling 経由)
        _generate_page_images(file_path, doc_name, prompts_dir, extracted_data)

        # 罫線プレビュー画像・プロンプトの生成
        for _page_layout in layout_data:
            _pn = _page_layout.get('page_number', 1)
            _pdir = prompts_dir / f"page_{_pn}"
            _pdir.mkdir(parents=True, exist_ok=True)

            _pdf_img = _pdir / f"{doc_name}_page{_pn}.png"
            _preview = _pdir / f"{doc_name}_excel_page{_pn}.png"
            _shifts = _page_shifts.get(_pn, {'row_shift': 0, 'col_shift': 0})
            try:
                generate_border_preview(
                    _page_layout, grid_params, str(_preview),
                    pdf_image_path=str(_pdf_img),
                    row_shift=_shifts['row_shift'],
                    col_shift=_shifts['col_shift'],
                )
            except Exception as _e:
                logger.warning(f"  ページ {_pn}: 罫線プレビュー生成に失敗: {_e}")

            # プロンプトテキスト生成
            _gp_for_prompt = dict(grid_params)
            _gp_for_prompt.setdefault('position_tolerance_cells', '1\u301c2')
            _elems = _page_layout.get('elements', [])
            _all_end_rows = [e.get('end_row', e.get('row', 1)) for e in _elems if e.get('type') == 'border_rect']
            _all_end_cols = [e.get('end_col', e.get('col', 1)) for e in _elems if e.get('type') == 'border_rect']
            _gp_for_prompt['content_max_row'] = max(_all_end_rows) if _all_end_rows else grid_params['max_rows']
            _gp_for_prompt['content_max_col'] = max(_all_end_cols) if _all_end_cols else grid_params['max_cols']
            _prompt_text = VISUAL_REVIEW_PROMPT.format(page_number=_pn, **_gp_for_prompt)
            (_pdir / f"{doc_name}_visual_review_page{_pn}.txt").write_text(_prompt_text, encoding="utf-8")

            _corr_path = _pdir / f"{doc_name}_visual_corrections_page{_pn}.json"
            if not _corr_path.exists():
                _corr_path.write_text('{"corrections": []}', encoding="utf-8")

        # Gemini 自動検証 (収束ループ: 最大 gemini_max_iterations 回)
        if gemini_verify:
            total_applied = 0
            try:
                for iteration in range(1, gemini_max_iterations + 1):
                    logger.info(f"  [Gemini 検証] イテレーション {iteration}/{gemini_max_iterations}")

                    # 最新の layout を読み直す (前回の補正が反映済み)
                    if iteration > 1:
                        layout_data = json.loads(
                            Path(out_dir / layout_json_name).read_text(encoding="utf-8")
                        )
                        # プレビュー画像を再生成
                        for _pl in layout_data:
                            _pn = _pl.get('page_number', 1)
                            _pdir = prompts_dir / f"page_{_pn}"
                            _preview = _pdir / f"{doc_name}_excel_page{_pn}.png"
                            _pdf_img = _pdir / f"{doc_name}_page{_pn}.png"
                            _shifts = _page_shifts.get(_pn, {'row_shift': 0, 'col_shift': 0})
                            try:
                                generate_border_preview(
                                    _pl, grid_params, str(_preview),
                                    pdf_image_path=str(_pdf_img),
                                    row_shift=_shifts['row_shift'],
                                    col_shift=_shifts['col_shift'],
                                )
                            except Exception:
                                pass

                    all_corrections = verify_all_pages(
                        prompts_dir=str(prompts_dir),
                        pdf_name=doc_name,
                        layout_data=layout_data,
                        grid_params=grid_params,
                        model=gemini_model,
                        max_iterations=1,
                    )

                    if not all_corrections:
                        logger.info(f"  [Gemini 検証] イテレーション {iteration}: 差異なし - 収束完了")
                        break

                    merged_corrections = []
                    for page_corrections in all_corrections.values():
                        merged_corrections.extend(page_corrections.get("corrections", []))

                    if not merged_corrections:
                        logger.info(f"  [Gemini 検証] イテレーション {iteration}: 修正なし - 収束完了")
                        break

                    corrections_json = json.dumps(
                        {"corrections": merged_corrections}, ensure_ascii=False
                    )
                    self.apply_corrections(
                        doc_name, corrections_json,
                        specific_out_dir=str(out_dir),
                        layout_json_name=layout_json_name,
                    )
                    self.rerender_after_corrections(
                        doc_name, grid_size=grid_size,
                        specific_out_dir=str(out_dir),
                    )
                    total_applied += len(merged_corrections)
                    logger.info(
                        f"  [Gemini 検証] イテレーション {iteration}: "
                        f"{len(merged_corrections)} 件適用 (累計 {total_applied} 件)"
                    )

                if total_applied > 0:
                    logger.info(f"  Gemini 自動補正完了: 累計 {total_applied} 件適用")
            except Exception as e:
                logger.warning(f"  Gemini 視覚検証をスキップ: {e}")

        logger.info(f"--- [auto] 完了: {doc_name} ({grid_size}) ---")
        return {
            "xlsx_path": str(xlsx_path),
            "layout_json": str(output_json_path),
            "grid_params": grid_params,
        }

    def apply_corrections(
        self,
        doc_name: str,
        corrections_json: str,
        specific_out_dir: str = None,
        layout_json_name: str = None,
    ) -> None:
        """修正指示を layout JSON に適用する。"""
        if specific_out_dir:
            out_dir = Path(specific_out_dir)
        else:
            out_dir = self.output_base_dir / doc_name

        _layout_json_name = layout_json_name or f"{doc_name}_layout.json"
        output_json_path = out_dir / _layout_json_name

        if not output_json_path.exists():
            raise FileNotFoundError(f"layout JSON が見つかりません: {output_json_path}")

        layout = json.loads(output_json_path.read_text(encoding="utf-8"))

        try:
            corrections_data = json.loads(corrections_json)
            corrections = corrections_data.get("corrections", [])
        except json.JSONDecodeError as e:
            raise ValueError(f"corrections JSON のパースに失敗: {e}")

        page_map: dict = {p["page_number"]: p["elements"] for p in layout}

        content_bounds: dict = {}
        for p in layout:
            pn = p["page_number"]
            border_elems = [e for e in p["elements"] if e.get("type") == "border_rect"]
            if border_elems:
                content_bounds[pn] = {
                    "max_row": max(e.get("end_row", e["row"]) for e in border_elems),
                    "max_col": max(e.get("end_col", e["col"]) for e in border_elems),
                }
            else:
                content_bounds[pn] = {"max_row": 9999, "max_col": 9999}

        applied = 0
        for c in corrections:
            action = c.get("action")
            page_no = c.get("page", 1)
            elements = page_map.get(page_no)
            if elements is None:
                continue

            if action == "add_text":
                elements.append({
                    "type": "text",
                    "content": c["content"],
                    "row": c["row"],
                    "col": c["col"],
                    "end_col": c["col"] + len(c["content"]),
                })
                applied += 1

            elif action == "fix_text":
                for elem in elements:
                    if elem.get("type") == "text" and elem["row"] == c["row"] and elem["col"] == c["col"]:
                        elem["row"] = c["new_row"]
                        elem["col"] = c["new_col"]
                        applied += 1
                        break

            elif action == "add_border":
                _end_row = c.get("end_row") or c.get("row_end", c["row"])
                _end_col = c.get("end_col") or c.get("col_end", c["col"])
                bounds = content_bounds.get(page_no, {})
                _end_row = min(_end_row, bounds.get("max_row", _end_row))
                _end_col = min(_end_col, bounds.get("max_col", _end_col))
                elements.append({
                    "type": "border_rect",
                    "row": c["row"], "end_row": _end_row,
                    "col": c["col"], "end_col": _end_col,
                    "borders": c.get("borders", {"top": True, "bottom": True, "left": True, "right": True}),
                })
                applied += 1

            elif action == "remove_border":
                _r = c["row"]
                _er = c.get("end_row") or c.get("row_end", _r)
                _co = c["col"]
                _ec = c.get("end_col") or c.get("col_end", _co)

                # 指定範囲と重なる border_rect を検出し、重なり部分の罫線を消す
                new_elements = []
                for e in elements:
                    if e.get("type") != "border_rect":
                        new_elements.append(e)
                        continue

                    # 重複判定（overlap）
                    overlaps = (e["row"] < _er and e["end_row"] > _r and
                                e["col"] < _ec and e["end_col"] > _co)

                    if not overlaps:
                        new_elements.append(e)
                        continue

                    # 完全包含なら削除
                    if (e["row"] >= _r and e["end_row"] <= _er and
                            e["col"] >= _co and e["end_col"] <= _ec):
                        applied += 1
                        continue

                    # 部分重複: 重なっている辺の borders を False に
                    borders = dict(e.get("borders", {"top": True, "bottom": True, "left": True, "right": True}))
                    modified = False
                    # 上辺が指定範囲内
                    if _r <= e["row"] < _er and e["col"] < _ec and e["end_col"] > _co:
                        borders["top"] = False
                        modified = True
                    # 下辺が指定範囲内
                    if _r < e["end_row"] <= _er and e["col"] < _ec and e["end_col"] > _co:
                        borders["bottom"] = False
                        modified = True
                    # 左辺が指定範囲内
                    if _co <= e["col"] < _ec and e["row"] < _er and e["end_row"] > _r:
                        borders["left"] = False
                        modified = True
                    # 右辺が指定範囲内
                    if _co < e["end_col"] <= _ec and e["row"] < _er and e["end_row"] > _r:
                        borders["right"] = False
                        modified = True

                    if modified:
                        e["borders"] = borders
                        applied += 1
                    # borders が全て False でなければ残す
                    if any(borders.values()):
                        new_elements.append(e)
                    else:
                        applied += 1

                elements[:] = new_elements

        updated_json = json.dumps(layout, ensure_ascii=False)
        output_json_path.write_text(updated_json, encoding="utf-8")
        logger.info(f"[correct] {applied} 件の修正を適用: {output_json_path}")

    def rerender_after_corrections(
        self,
        doc_name: str,
        grid_size: str,
        specific_out_dir: str = None,
    ) -> str:
        """修正済み layout JSON から Excel を再レンダリングする。"""
        out_dir = Path(specific_out_dir) if specific_out_dir else self.output_base_dir / doc_name

        layout_path = out_dir / f"{doc_name}_{grid_size}_layout.json"
        grid_params_path = out_dir / f"{doc_name}_{grid_size}_grid_params.json"
        xlsx_path = out_dir / f"{doc_name}.xlsx"

        if not layout_path.exists():
            raise FileNotFoundError(f"layout JSON が見つかりません: {layout_path}")
        if not grid_params_path.exists():
            raise FileNotFoundError(f"grid_params JSON が見つかりません: {grid_params_path}")

        layout = json.loads(layout_path.read_text(encoding="utf-8"))
        grid_params = json.loads(grid_params_path.read_text(encoding="utf-8"))

        render_layout_to_xlsx(layout, grid_params, str(xlsx_path))
        logger.info(f"  rerender 完了: {xlsx_path.name}")
        return str(xlsx_path)


# ---------------------------------------------------------------------------
# PDF ページ画像生成
# ---------------------------------------------------------------------------

def _generate_page_images(
    file_path: str,
    doc_name: str,
    prompts_dir: Path,
    extracted_data: dict,
) -> None:
    """ドキュメントのページ画像を生成する。PDF の場合は docling/pypdfium2 を使用。"""
    path = Path(file_path)
    suffix = path.suffix.lower()

    if suffix == '.pdf':
        try:
            import pypdfium2 as pdfium
            pdf = pdfium.PdfDocument(file_path)
            for page_idx in range(len(pdf)):
                page_num = page_idx + 1
                page_dir = prompts_dir / f"page_{page_num}"
                page_dir.mkdir(parents=True, exist_ok=True)

                page = pdf[page_idx]
                bitmap = page.render(scale=2.0)  # 144 DPI 相当
                pil_image = bitmap.to_pil()
                pil_image.save(str(page_dir / f"{doc_name}_page{page_num}.png"))
            pdf.close()
            logger.info(f"  PDF ページ画像を生成しました")
        except ImportError:
            logger.warning("pypdfium2 がインストールされていません。ページ画像の生成をスキップします。")
        except Exception as e:
            logger.warning(f"PDF ページ画像の生成に失敗: {e}")
    else:
        logger.info(f"  {suffix} 形式のページ画像生成は未対応（Gemini 検証はスキップされます）")
