# TextHarvester v2 (`zv2.py`)

`zv2.py` extracts selectable Persian and English text from PDF and PowerPoint files and writes one output per source file. It is a more complete version of `z.py` with command-line options, UTF-8 text output, optional Word output, logging, and Persian/RTL cleanup.

## Why Persian PDF text gets scrambled

Some PDFs store Persian text as visually positioned glyphs instead of logical Unicode words. A normal extractor can therefore return text like reversed words, Arabic presentation-form characters, and broken word order. `zv2.py` improves this by:

- normalizing Unicode presentation forms with `NFKC`;
- converting Arabic variants of common Persian characters and digits;
- removing hidden bidi control marks that often confuse editors;
- detecting RTL-heavy lines;
- trying multiple repair strategies and choosing the most readable line;
- writing Word paragraphs with right-to-left paragraph and run settings.

> Important: this script extracts selectable text only. Scanned PDFs that contain images of pages need OCR first.

## Installation

Recommended:

```bash
pip install pymupdf python-pptx python-docx arabic-reshaper python-bidi
```

Minimum for PDF-to-text only:

```bash
pip install pymupdf
```

Minimum for PowerPoint extraction:

```bash
pip install python-pptx
```

Minimum for Word `.docx` output:

```bash
pip install python-docx
```

`arabic-reshaper` and `python-bidi` are optional but recommended for plain `.txt` display in simple editors and terminals.

## Quick start

```bash
python zv2.py --input ./source_documents --output ./extracted_text
```

Process a single PDF:

```bash
python zv2.py --input ./file.pdf --output ./out
```

Create only UTF-8 text files:

```bash
python zv2.py --input ./source_documents --output ./extracted_text --txt-only
```

## Output

For every supported input file, the script creates:

- `filename.txt` — UTF-8 plain text.
- `filename.docx` — Word document with RTL-aware Persian paragraphs, unless `--txt-only` is used.
- `extraction_log.txt` — processing log in the output directory.

Existing files are not overwritten by default. The script creates names like `file (2).txt`. Use `--overwrite` if you want replacement.

## Supported input files

- `.pdf`
- `.pptx`
- `.pptm`

Legacy `.ppt` files are not supported by `python-pptx`; convert them to `.pptx` first.

## Command-line options

```text
--input, -i PATH       Input file or directory.
--output, -o PATH      Output directory.
--no-notes             Skip PowerPoint speaker notes.
--no-sort              Disable PyMuPDF text sorting.
--txt-only             Write only .txt files.
--overwrite            Replace existing output files.
--rtl-strategy MODE    auto, reverse, bidi, or none.
```

### RTL strategies

- `auto` — default; compares original, reversed, and bidi-reordered candidates.
- `reverse` — force visual-order reversal for Persian-heavy lines.
- `bidi` — use the Unicode bidi algorithm when `python-bidi` is installed.
- `none` — only normalize Unicode; do not reorder lines.

If a particular PDF still looks wrong, rerun it with `--rtl-strategy reverse` or `--rtl-strategy none` and compare the outputs.

## Notes for best results

- Use modern fonts such as Tahoma, Vazirmatn, B Nazanin, or Segoe UI in Word.
- Open `.txt` files in an editor with UTF-8 and bidi support.
- If there is no selectable text, run OCR before using this script.
- PDF extraction quality depends on how the PDF was created; no non-OCR tool can perfectly recover every broken PDF.
- If optional bidi processing cannot handle a malformed PDF line, `zv2.py` skips that optional candidate and continues extraction instead of failing the whole file.
