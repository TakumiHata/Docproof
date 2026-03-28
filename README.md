# Docproof

PDF to grid-paper (方眼紙) Excel converter with high-precision layout reproduction.

## Overview

Docproof converts PDF documents into Excel files that faithfully reproduce the original layout using a fine grid-paper approach. It combines **pdfplumber** for precise geometric extraction (lines, rectangles, text coordinates, fonts) with **docling's TableFormer AI** for detecting borderless tables that rule-based extraction misses.

An optional **Gemini API** visual verification step compares the original PDF page with the generated Excel preview, automatically detecting and correcting border discrepancies.

## Architecture

```
PDF Input
  │
  ├── pdfplumber ──→ Text, borders, lines, rectangles, fonts (geometric data)
  └── docling ─────→ TableFormer AI (borderless table detection, supplementary)
         │
         ▼
  Grid Coordinate Mapping (A4: 67 cols × 53 rows)
         │
         ▼
  Layout JSON Generation (border_rect + text elements)
         │
         ▼
  Excel Rendering (openpyxl, cell-by-cell borders, text placement)
         │
         ▼
  [Optional] Gemini Visual Verification (up to 5 iterations)
         │
         ▼
  Output: .xlsx
```

## Quick Start

### 1. Setup

```bash
cp .env.example .env
# Edit .env and set GEMINI_API_KEY (optional, for visual verification)
```

### 2. Run with Docker

```bash
docker compose up --build
```

Open **http://localhost:8000** in your browser.

### 3. Upload & Convert

1. Drag and drop a PDF file
2. Configure options (OCR, Gemini Auto-Verify)
3. Click **Convert**
4. Download the generated Excel file

## CLI Usage

```bash
# Auto conversion (all PDFs in data/in/)
docker compose exec app python -m src.main auto

# Specific file
docker compose exec app python -m src.main auto --file data/in/document.pdf

# With OCR (for scanned PDFs)
docker compose exec app python -m src.main auto --file document.pdf --ocr

# Without Gemini verification
docker compose exec app python -m src.main auto --file document.pdf --no-gemini

# Apply manual corrections
docker compose exec app python -m src.main correct

# Convert to Markdown (docling native)
docker compose exec app python -m src.main convert --file document.pdf
```

## Key Features

### Hybrid Extraction
- **pdfplumber**: Extracts all geometric primitives - lines, rectangles, text with coordinates, font names, sizes, colors, vertical text
- **docling TableFormer**: AI-based table detection that catches tables without visible borders

### Grid-Paper Excel Generation
- **67 × 53 grid** for A4 (cell: 3.13mm × 5.60mm), auto-detected A3/landscape support
- Borders drawn cell-by-cell (no merging) for maximum compatibility
- Text placed at grid-mapped coordinates with font preservation
- Edge reconstruction from h_edges/v_edges with table boundary clipping
- Excel Online compatible (t="n" attribute fix)

### Gemini Visual Verification
- Compares original PDF page image with generated border preview
- Detects missing borders (`add_border`) and extra borders (`remove_border`)
- Convergence loop: repeats up to 5 times until no differences found
- Model: `gemini-2.5-flash` (configurable via `--gemini-model`)

### Web UI
- FastAPI + vanilla HTML/JS single-page app
- Drag & drop upload, background conversion, progress polling
- Direct download of generated Excel files

## Project Structure

```
Docproof/
├── src/
│   ├── main.py                    # CLI entry point
│   ├── core/
│   │   ├── pipeline.py            # Main conversion pipeline
│   │   └── gemini_verifier.py     # Gemini API visual verification
│   ├── parser/
│   │   └── docling_extractor.py   # Hybrid extraction (pdfplumber + docling)
│   ├── renderer/
│   │   └── excel_renderer.py      # Grid-paper Excel generation
│   ├── templates/
│   │   └── prompts.py             # Grid config + Gemini prompts
│   ├── utils/
│   │   └── logger.py
│   └── web/
│       ├── app.py                 # FastAPI backend
│       └── templates/
│           └── index.html         # Web UI
├── data/
│   ├── in/                        # Input files
│   └── out/                       # Output results
├── Dockerfile
├── docker-compose.yml
├── pyproject.toml
└── .env.example
```

## Dependencies

- **pdfplumber** - PDF geometric data extraction
- **docling** - AI-powered document structure analysis
- **openpyxl** - Excel file generation
- **Pillow** - Preview image generation
- **google-genai** - Gemini API client
- **FastAPI / Uvicorn** - Web server
- **pypdfium2** - PDF page image rendering

## Configuration

### Environment Variables

| Variable | Required | Description |
|----------|----------|-------------|
| `GEMINI_API_KEY` | No | Google AI Studio API key for visual verification |

### Grid Sizes

| Paper | Cols × Rows | Cell Size | Excel Col Width |
|-------|-------------|-----------|-----------------|
| A4 Portrait | 67 × 53 | 3.13mm × 5.60mm | 1.25 |
| A4 Landscape | 80 × 45 | 3.13mm × 5.60mm | 1.25 |
| A3 Portrait | 100 × 75 | 2.97mm × 5.60mm | 1.25 |
| A3 Landscape | 120 × 67 | 2.97mm × 5.60mm | 1.25 |
