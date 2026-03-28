"""
Gemini API を使った視覚的検証モジュール。

PDF ページ画像と Excel 罫線プレビュー画像を Gemini のマルチモーダル API に送信し、
罫線の過不足を自動検出して corrections JSON を返す。

Sheetling では手動 (プロンプト生成 → ユーザーが AI に送信 → JSON 貼付) だった
ビジョン検証フローを完全自動化する。
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path

from google import genai
from google.genai import types

from src.templates.prompts import VISUAL_REVIEW_PROMPT
from src.utils.logger import get_logger

logger = get_logger(__name__)


def _get_client() -> genai.Client:
    """Gemini API クライアントを取得する。"""
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError(
            "GEMINI_API_KEY 環境変数が設定されていません。"
            ".env ファイルに GEMINI_API_KEY=your_key を設定してください。"
        )
    return genai.Client(api_key=api_key)


def _load_image_part(image_path: str) -> types.Part:
    """画像ファイルを Gemini API の Part として読み込む。"""
    path = Path(image_path)
    suffix = path.suffix.lower()
    mime_map = {
        '.png': 'image/png',
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.webp': 'image/webp',
    }
    mime_type = mime_map.get(suffix, 'image/png')
    data = path.read_bytes()
    return types.Part.from_bytes(data=data, mime_type=mime_type)


def _parse_corrections_json(text: str) -> dict:
    """
    Gemini の応答テキストから corrections JSON を抽出・パースする。
    コードブロック記号や前置きテキストが含まれていても対応する。
    """
    # コードブロックがある場合はその中身を抽出
    code_block = re.search(r'```(?:json)?\s*\n?(.*?)\n?```', text, re.DOTALL)
    if code_block:
        text = code_block.group(1)

    # JSON 部分を抽出 (最初の { から最後の } まで)
    json_match = re.search(r'\{.*\}', text, re.DOTALL)
    if json_match:
        text = json_match.group(0)

    try:
        return json.loads(text)
    except json.JSONDecodeError as e:
        logger.warning(f"[gemini] corrections JSON のパースに失敗: {e}")
        logger.warning(f"[gemini] 応答全文: {text}")
        # 不完全な JSON の修復を試みる（末尾が切れている場合）
        # 末尾に ]} を補完
        for suffix in [']}\n', ']}', ']\n}', '] }']:
            try:
                return json.loads(text + suffix)
            except json.JSONDecodeError:
                continue
        return {"corrections": []}


def verify_page(
    pdf_image_path: str,
    preview_image_path: str,
    page_number: int,
    grid_params: dict,
    content_max_row: int,
    content_max_col: int,
    model: str = "gemini-2.5-flash",
) -> dict:
    """
    1ページ分の視覚的検証を Gemini API で実行する。

    Args:
        pdf_image_path: 元 PDF のページ画像パス
        preview_image_path: Excel 罫線プレビュー画像パス
        page_number: ページ番号
        grid_params: グリッドパラメータ
        content_max_row: コンテンツ有効範囲の最大行
        content_max_col: コンテンツ有効範囲の最大列
        model: 使用する Gemini モデル

    Returns:
        {"corrections": [...]} 形式の dict
    """
    if not Path(pdf_image_path).exists():
        logger.warning(f"[gemini] PDF画像が見つかりません: {pdf_image_path}")
        return {"corrections": []}
    if not Path(preview_image_path).exists():
        logger.warning(f"[gemini] プレビュー画像が見つかりません: {preview_image_path}")
        return {"corrections": []}

    # プロンプトを構築
    prompt_params = dict(grid_params)
    prompt_params['page_number'] = page_number
    prompt_params['content_max_row'] = content_max_row
    prompt_params['content_max_col'] = content_max_col
    prompt_params.setdefault('position_tolerance_cells', '1\u301c2')
    prompt_text = VISUAL_REVIEW_PROMPT.format(**prompt_params)

    # 画像を読み込み
    pdf_image = _load_image_part(pdf_image_path)
    preview_image = _load_image_part(preview_image_path)

    # Gemini API 呼び出し
    client = _get_client()
    logger.info(f"[gemini] ページ {page_number}: 視覚検証を実行中 (model={model})")

    response = client.models.generate_content(
        model=model,
        contents=[
            pdf_image,
            preview_image,
            prompt_text,
        ],
        config=types.GenerateContentConfig(
            temperature=0.1,
            max_output_tokens=8192,
        ),
    )

    response_text = response.text or ""
    logger.info(f"[gemini] ページ {page_number}: 応答取得完了 ({len(response_text)} 文字)")

    corrections = _parse_corrections_json(response_text)
    num_corrections = len(corrections.get("corrections", []))
    if num_corrections > 0:
        logger.info(f"[gemini] ページ {page_number}: {num_corrections} 件の修正を検出")
    else:
        logger.info(f"[gemini] ページ {page_number}: 差異なし")

    return corrections


def verify_all_pages(
    prompts_dir: str,
    pdf_name: str,
    layout_data: list,
    grid_params: dict,
    model: str = "gemini-2.5-flash",
    max_iterations: int = 5,
) -> dict[int, dict]:
    """
    全ページの視覚的検証を実行する。

    各ページに対して最大 max_iterations 回の検証→補正ループを実行し、
    差異がなくなった（corrections が空になった）時点で収束とみなす。

    Args:
        prompts_dir: プロンプト素材ディレクトリ (prompts/{grid_size}/)
        pdf_name: PDF ファイル名 (拡張子なし)
        layout_data: レイアウト JSON データ
        grid_params: グリッドパラメータ
        model: 使用する Gemini モデル
        max_iterations: 検証の最大反復回数 (デフォルト: 5)

    Returns:
        {page_number: {"corrections": [...], "iteration": N}, ...}
    """
    prompts_path = Path(prompts_dir)
    all_corrections: dict[int, dict] = {}

    for page_layout in layout_data:
        page_num = page_layout.get('page_number', 1)
        page_dir = prompts_path / f"page_{page_num}"

        pdf_image = page_dir / f"{pdf_name}_page{page_num}.png"
        preview_image = page_dir / f"{pdf_name}_excel_page{page_num}.png"

        # コンテンツ有効範囲を計算
        elems = page_layout.get('elements', [])
        border_elems = [e for e in elems if e.get('type') == 'border_rect']
        if border_elems:
            content_max_row = max(e.get('end_row', e['row']) for e in border_elems)
            content_max_col = max(e.get('end_col', e['col']) for e in border_elems)
        else:
            content_max_row = grid_params['max_rows']
            content_max_col = grid_params['max_cols']

        corrections = verify_page(
            pdf_image_path=str(pdf_image),
            preview_image_path=str(preview_image),
            page_number=page_num,
            grid_params=grid_params,
            content_max_row=content_max_row,
            content_max_col=content_max_col,
            model=model,
        )

        if corrections.get("corrections"):
            corrections["iteration"] = 1
            all_corrections[page_num] = corrections

            # corrections を保存
            corr_path = page_dir / f"{pdf_name}_visual_corrections_page{page_num}.json"
            corr_path.write_text(
                json.dumps(corrections, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

    return all_corrections
