# Office Studio — AI Catalogue Maker + Office Tools + Visual Page Workspace

One local, private office platform. Your catalogues, products and files never leave this computer unless you enable a cloud AI provider yourself.

## Run on Windows (easiest)
1. Install Python 3.11+ from python.org (tick "Add Python to PATH").
2. Optional but recommended: install LibreOffice (Word/Excel/PowerPoint rendering) and Tesseract OCR with the **ben** language (Bangla OCR).
3. Double-click **run.bat**. First run installs dependencies, then opens http://127.0.0.1:8765

## Run on Linux/Mac
`./run.sh` then open http://127.0.0.1:8765

## Docker
`docker compose up --build` (includes LibreOffice + Tesseract English/Bangla)

## Main workflow
1. **Reference Catalogues** — upload existing DOCX/DOC/PDF/scanned/image catalogues. Formatting (page, margins, fonts), structure, products, specifications and images are learned into a reusable style profile + Product Library. Originals preserved.
2. **Create New Catalogue** — upload any Excel item list, map columns (auto-detected), pick a design or reference style.
3. **Review** — every item shows match confidence (exact/strong/possible/none). Known products reuse description, specs, brand/model and image automatically — including aliases like "Multi Parameter Patient Monitor" → "Multipara Monitor". Unknown specs are marked *to be confirmed*, never invented.
4. **Generate** — professional editable DOCX (cover, contents, product pages, spec tables, header/footer, page numbers) with a QA report.
5. **Save to library** — approved products join the permanent knowledge base; duplicates are merged as aliases, versions are kept.

## Office Tools (99 tools)
PDF, Word, Excel, Image, OCR, Comparison, File Management and Document Creation categories — conversions, merge/split/rotate/compress/protect, tables extraction, data cleaning, formula assistant, background removal, ZIP, batch processing with honest per-file errors.

## Visual Page Workspace
Upload PDFs / Word / Excel / PowerPoint / images and see **real page thumbnails**. Select, drag-reorder, rotate, delete, duplicate, extract, split into named groups, merge across documents, undo/redo, zoom, full preview — export is verified to match the displayed order.

## AI (optional)
Settings → AI Learning & Knowledge: connect any OpenAI-compatible provider (OpenAI, local Ollama/LM Studio, etc.) for drafted descriptions. Everything else works fully offline/local. The AI is instructed never to invent specs/brands/models.

## Data & backup
Everything lives in `data/` (SQLite + files). Settings → Download full backup. Restore by unzipping into `data/` while stopped.

## Honest limitations
- Reference layout recreation is close (fonts/margins/colours/layout), not pixel-identical to the original.
- PDF→Word is an editable reconstruction; very complex layouts need review. PDF→PowerPoint is visual (page image + text).
- Bangla OCR requires Tesseract `ben` data (included in Docker). English OCR works out of the box.
- Background removal is plain-background based; complex scenes need review.
- Word page operations run on the rendered PDF (Word content flows); originals always preserved.
- Excel merge copies values, not source formatting/formulas.

## Tests
`.venv/bin/python tests/test_workflow.py` — 23 end-to-end checks (reference learning, Excel mapping, alias matching, DOCX QA, office tools, 20-page visual workspace extract/reorder/rotate/split verification).
