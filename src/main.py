"""
Docproof CLI エントリーポイント。

コマンド:
  auto     ドキュメント → Excel 自動生成 (+ Gemini 視覚検証)
  correct  修正指示を適用して Excel を再生成
  convert  docling ネイティブ変換 (Markdown 出力)
"""

import argparse
import json
from pathlib import Path

from src.core.pipeline import DocproofPipeline
from src.utils.logger import get_logger

logger = get_logger(__name__)

# docling が対応する入力形式
SUPPORTED_EXTENSIONS = {'.pdf', '.pptx', '.docx', '.xlsx', '.md', '.html', '.htm'}


def _find_input_files(args_file: str | None, extensions: set[str] = SUPPORTED_EXTENSIONS) -> list[Path]:
    """入力ファイルを検索する。"""
    if args_file:
        p = Path(args_file)
        if p.exists():
            return [p]
        # 拡張子なし → data/in 配下を検索
        for ext in extensions:
            candidate = Path("data/in") / f"{args_file}{ext}"
            if candidate.exists():
                return [candidate]
        # パターン検索
        found = []
        for ext in extensions:
            found.extend(Path("data/in").rglob(f"*{args_file}*{ext}"))
        return found
    else:
        found = []
        for ext in extensions:
            found.extend(Path("data/in").rglob(f"*{ext}"))
        return sorted(found)


def main():
    parser = argparse.ArgumentParser(description="Docproof: docling-powered document conversion")
    parser.add_argument(
        "command",
        choices=["auto", "correct", "convert"],
        help=(
            "auto: ドキュメントから Excel を自動生成, "
            "correct: Gemini/手動の修正指示を適用して Excel を再生成, "
            "convert: docling ネイティブ変換 (Markdown 出力)"
        ),
    )
    parser.add_argument(
        "--file",
        type=str,
        help="入力ファイル名またはパス。省略時は data/in 内の全対応ファイルを処理。",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="OCR を有効にする (スキャン PDF 用)",
    )
    parser.add_argument(
        "--no-gemini",
        action="store_true",
        help="Gemini API による視覚検証をスキップする",
    )
    parser.add_argument(
        "--gemini-model",
        type=str,
        default="gemini-2.5-flash",
        help="使用する Gemini モデル (デフォルト: gemini-2.5-flash)",
    )
    args = parser.parse_args()

    pipeline = DocproofPipeline("data/out")

    if args.command == "auto":
        files = _find_input_files(args.file)
        if not files:
            logger.warning("処理対象のファイルが見つかりません。")
            return

        for file_path in files:
            try:
                pipeline.auto_layout(
                    str(file_path),
                    grid_size="fine",
                    use_ocr=args.ocr,
                    gemini_verify=not args.no_gemini,
                    gemini_model=args.gemini_model,
                )
            except Exception as e:
                logger.error(f"auto failed for {file_path.name}: {e}", exc_info=True)

    elif args.command == "correct":
        from src.templates.prompts import GRID_SIZES
        all_grid_sizes = list(GRID_SIZES.keys())

        output_base_dir = Path("data/out")
        in_base_dir = Path("data/in")

        if args.file:
            file_path_obj = Path(args.file)
            file_stem = file_path_obj.stem
            try:
                rel = file_path_obj.parent.relative_to(in_base_dir)
                out_dirs = [output_base_dir / rel]
            except ValueError:
                candidate_dirs = [
                    d for d in output_base_dir.rglob("*")
                    if d.is_dir() and any(d.glob(f"{file_stem}_*_layout.json"))
                ]
                out_dirs = candidate_dirs if candidate_dirs else [output_base_dir / file_stem]
        else:
            out_dir_set = set()
            for p in output_base_dir.rglob("*_visual_corrections*.json"):
                if p.parent.name.startswith("page_"):
                    if p.parent.parent.name == "prompts":
                        out_dir_set.add(p.parent.parent.parent)
                    else:
                        out_dir_set.add(p.parent.parent.parent.parent)
                else:
                    out_dir_set.add(p.parent.parent)
            out_dirs = sorted(out_dir_set)

        if not out_dirs:
            logger.warning("修正ファイルが見つかりませんでした。")
            return

        for out_dir in out_dirs:
            if not out_dir.exists():
                continue

            layout_files = list(out_dir.glob("*_layout.json"))
            if not layout_files:
                continue

            pairs: list[tuple[str, str]] = []
            for lf in layout_files:
                stem = lf.stem
                if stem.endswith("_layout"):
                    stem = stem[:-len("_layout")]
                for gs in all_grid_sizes:
                    if stem.endswith(f"_{gs}"):
                        pairs.append((stem[:-len(f"_{gs}")], gs))
                        break

            if not pairs:
                continue

            for doc_name, grid_size in pairs:
                layout_json_name = f"{doc_name}_{grid_size}_layout.json"
                try:
                    prompts_dir = out_dir / "prompts" / grid_size
                    page_files = sorted(prompts_dir.glob("page_*/*_visual_corrections_page*.json"))
                    if not page_files:
                        page_files = sorted(prompts_dir.glob("*_visual_corrections_page*.json"))

                    if page_files:
                        merged = []
                        for pf in page_files:
                            data = json.loads(pf.read_text(encoding="utf-8"))
                            merged.extend(data.get("corrections", []))
                        corrections_json = json.dumps({"corrections": merged}, ensure_ascii=False)

                        pipeline.apply_corrections(
                            doc_name, corrections_json,
                            specific_out_dir=str(out_dir),
                            layout_json_name=layout_json_name,
                        )
                        pipeline.rerender_after_corrections(
                            doc_name, grid_size=grid_size,
                            specific_out_dir=str(out_dir),
                        )
                        logger.info(f"correct 完了: {doc_name} ({out_dir.name}, {grid_size})")
                    else:
                        logger.warning(f"{doc_name} ({grid_size}): 修正ファイルが見つかりません")

                except Exception as e:
                    logger.error(f"correct failed for {doc_name} ({grid_size}): {e}", exc_info=True)

    elif args.command == "convert":
        files = _find_input_files(args.file)
        if not files:
            logger.warning("処理対象のファイルが見つかりません。")
            return

        from src.parser.docling_extractor import export_to_markdown

        for file_path in files:
            try:
                md_text = export_to_markdown(str(file_path))
                doc_name = file_path.stem
                out_dir = Path("data/out")
                try:
                    rel = file_path.parent.relative_to(Path("data/in"))
                    out_dir = out_dir / rel
                except ValueError:
                    out_dir = out_dir / doc_name
                    out_dir.mkdir(parents=True, exist_ok=True)
                    md_path = out_dir / f"{doc_name}.md"
                    md_path.write_text(md_text, encoding="utf-8")
                    logger.info(f"convert 完了: {md_path}")
            except Exception as e:
                logger.error(f"convert failed for {file_path.name}: {e}", exc_info=True)


if __name__ == "__main__":
    main()
