# مستخرج الجداول — Arabic Table Extractor

A Windows desktop tool that turns Arabic tables — digital PDFs or photos of handwritten ledgers — into clean Excel workbooks, and checks its own work before saving.

## Why

Handwritten shipping ledgers (سركي) and scanned Arabic tables are slow to retype and easy to mistype. Generic OCR mangles Arabic handwriting and destroys cell types: dates stop being dates, codes like `0072` lose their leading zeros, and a time written `8:30` becomes the number `830`.

## What it does

- **Detects the columns** from the header row with Gemini.
- **Extracts every row** and keeps the cell type: dates stay dates, numbers stay numbers, codes stay text, times stay times (`8:30`, not `830`).
- **Verifies before saving.** For a digital PDF the result is compared against the PDF's own text layer. A photo has no text layer, so the app takes a second independent reading and compares the two.
- **Never saves silently when it is unsure.** Any disagreement becomes a row in a «مراجعة» (review) sheet, with the cell address, the value in the output and the value in the source. The final workbook is a copy of the review workbook you approved, so a correction you make in Excel is what actually gets saved.
- **Multiple table layouts** in one run go to separate sheets instead of being mixed into one.

## Requirements

- Windows, Python 3.10+
- A Google AI Studio API key (Gemini)

## Run

```
pip install google-generativeai pymupdf pandas openpyxl Pillow
python table_extractor.py
```

Paste your API key, add PDFs or images, choose the output workbook, then press «بدء الاستخراج».

## Build a standalone .exe

```
py -m PyInstaller --onefile --windowed --name TableExtractor table_extractor.py
```

The executable lands in `dist\TableExtractor.exe`.

## How verification works

| Source | Check |
| --- | --- |
| Digital PDF | Every value compared with the PDF's own text layer |
| Photo / scan | Two independent model readings compared with each other |

Two readings agreeing is agreement, not proof — which is why flagged cells are shown to a human instead of being auto-corrected.

## Limitations

- On photos there is no ground truth to compare against, so a cell both readings get wrong will not be flagged. Review the numbers you rely on.
- A Gemini API key is required; free-tier request limits slow down large batches.
