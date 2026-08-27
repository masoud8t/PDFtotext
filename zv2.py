#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TextHarvester v2 — Persian/English PDF and PowerPoint text extractor.

Creates one UTF-8 .txt file and, when python-docx is installed, one .docx file
for every supported input document. The extractor is designed for mixed Persian
(RTL) and English (LTR) documents and includes cleanup for the common PDF issue
where Persian text is returned in visual/reversed order or as Arabic presentation
forms.

Install recommended dependencies:
    pip install pymupdf python-pptx python-docx arabic-reshaper python-bidi

Examples:
    python zv2.py --input ./source_documents --output ./extracted_text
    python zv2.py --input file.pdf --output ./out --txt-only
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable

DEFAULT_INPUT_DIR = Path(r"C:\Users\14002312\project\textex\source_documents")
DEFAULT_OUTPUT_DIR = Path(r"C:\Users\14002312\project\textex\extracted_text")
FONT_NAME = "Tahoma"
FONT_SIZE = 11
SUPPORTED_EXTENSIONS = {".pdf", ".pptx", ".pptm"}

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # type: ignore[no-redef]
    except ImportError:
        fitz = None  # type: ignore[assignment]

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
except ImportError:
    Presentation = None  # type: ignore[assignment]
    MSO_SHAPE_TYPE = None  # type: ignore[assignment]

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
except ImportError:
    Document = None  # type: ignore[assignment]

try:
    import arabic_reshaper
except ImportError:
    arabic_reshaper = None  # type: ignore[assignment]

try:
    from bidi.algorithm import get_display
except ImportError:
    get_display = None  # type: ignore[assignment]

RTL_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
LATIN_RE = re.compile(r"[A-Za-z]")
WORD_RE = re.compile(r"\w+", re.UNICODE)
PUNCT_OPEN_TO_CLOSE = str.maketrans("()[]{}<>", ")([]}{><")
PERSIAN_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩يكة", "۰۱۲۳۴۵۶۷۸۹یکه")


class ExtractionError(Exception):
    """Raised when a file cannot be processed in a well-understood way."""


@dataclass
class Options:
    input_path: Path
    output_dir: Path
    include_notes: bool = True
    sort_pdf_blocks: bool = True
    txt_only: bool = False
    overwrite: bool = False
    rtl_strategy: str = "auto"  # auto, reverse, bidi, none


@dataclass
class Section:
    label: str
    blocks: list[str]


@dataclass
class FileResult:
    name: str
    ok: bool
    sections: int = 0
    chars: int = 0
    outputs: list[Path] | None = None
    error: str = ""


def contains_rtl(text: str) -> bool:
    return bool(RTL_RE.search(text))


def rtl_ratio(text: str) -> float:
    letters = [ch for ch in text if ch.isalpha()]
    if not letters:
        return 0.0
    return sum(1 for ch in letters if contains_rtl(ch)) / len(letters)


def _reverse_rtl_preserving_words(line: str) -> str:
    """Undo common PDF visual-order extraction for Persian lines.

    Many PDFs store shaped Persian glyphs from left to right. Reversing tokens
    restores word order while keeping embedded English words, numbers and dates
    readable. Parentheses/brackets are mirrored after reversal.
    """
    tokens = re.findall(r"\s+|\S+", line)
    reversed_tokens = [token[::-1].translate(PUNCT_OPEN_TO_CLOSE) if contains_rtl(token) else token for token in tokens[::-1]]
    return "".join(reversed_tokens).strip()


def _score_persian_readability(text: str) -> tuple[int, int, int]:
    normalized = unicodedata.normalize("NFKC", text)
    words = WORD_RE.findall(normalized)
    joined = " ".join(words)
    common_hits = sum(joined.count(w) for w in ("در", "از", "به", "برای", "که", "را", "این", "های", "است", "با"))
    isolated_forms = sum(1 for ch in text if "\uFE70" <= ch <= "\uFEFF" or "\uFB50" <= ch <= "\uFDFF")
    short_fragments = sum(1 for w in words if contains_rtl(w) and len(w) == 1)
    return (common_hits, -isolated_forms, -short_fragments)


def safe_bidi_display(line: str) -> str | None:
    """Return python-bidi display text, or None for lines it cannot handle.

    python-bidi can raise AssertionError on malformed or unexpected directional
    state from some PDFs. Extraction should never fail because one optional
    repair candidate failed, so callers treat None as "candidate unavailable".
    """
    if get_display is None:
        return None
    try:
        return get_display(line)
    except (AssertionError, ValueError, TypeError):
        return None


def normalize_text(text: str, rtl_strategy: str = "auto") -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n")
    text = unicodedata.normalize("NFKC", text).translate(PERSIAN_DIGITS)
    text = re.sub(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069]", "", text)
    text = re.sub(r"[ \t]+", " ", text)

    fixed_lines: list[str] = []
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue
        if rtl_strategy == "none" or not contains_rtl(line):
            fixed_lines.append(line)
            continue
        candidates = [line]
        if rtl_strategy in {"auto", "reverse"}:
            candidates.append(_reverse_rtl_preserving_words(line))
        if rtl_strategy in {"auto", "bidi"}:
            bidi_candidate = safe_bidi_display(line)
            if bidi_candidate:
                candidates.append(bidi_candidate)
        if rtl_strategy == "reverse":
            fixed_lines.append(candidates[1])
        elif rtl_strategy == "bidi":
            fixed_lines.append(candidates[-1])
        else:
            fixed_lines.append(max(candidates, key=_score_persian_readability))
    return "\n".join(fixed_lines)


def display_text_for_plain_output(text: str) -> str:
    """Return terminal/text-editor friendly Persian when optional libs exist."""
    if not contains_rtl(text) or arabic_reshaper is None or get_display is None:
        return text
    lines = []
    for line in text.split("\n"):
        if contains_rtl(line):
            display_line = safe_bidi_display(arabic_reshaper.reshape(line))
            lines.append(display_line if display_line is not None else line)
        else:
            lines.append(line)
    return "\n".join(lines)


def set_paragraph_rtl(paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    p_pr.append(bidi)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def style_run(run, rtl: bool) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        r_fonts.set(qn(attr), FONT_NAME)
    if rtl:
        rtl_el = OxmlElement("w:rtl")
        rtl_el.set(qn("w:val"), "1")
        r_pr.append(rtl_el)


class DocxWriter:
    def __init__(self, title: str) -> None:
        if Document is None:
            raise ExtractionError("python-docx is not installed")
        self.doc = Document()
        normal = self.doc.styles["Normal"]
        normal.font.name = FONT_NAME
        normal.font.size = Pt(FONT_SIZE)
        normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:cs"), FONT_NAME)
        self.doc.core_properties.title = title
        self.doc.core_properties.comments = "Generated by TextHarvester v2"

    def add_heading(self, text: str, level: int = 0) -> None:
        p = self.doc.add_heading(text, level=level)
        if contains_rtl(text):
            set_paragraph_rtl(p)

    def add_metadata(self, text: str) -> None:
        p = self.doc.add_paragraph()
        run = p.add_run(text)
        run.italic = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    def add_block(self, text: str) -> None:
        rtl = contains_rtl(text) and rtl_ratio(text) >= 0.25
        p = self.doc.add_paragraph()
        if rtl:
            set_paragraph_rtl(p)
        for index, line in enumerate(text.split("\n")):
            run = p.add_run(line)
            style_run(run, rtl)
            if index < len(text.split("\n")) - 1:
                run.add_break()

    def save(self, path: Path) -> None:
        self.doc.save(str(path))


def extract_pdf(path: Path, options: Options) -> list[Section]:
    if fitz is None:
        raise ExtractionError("PyMuPDF is not installed; run: pip install pymupdf")
    sections = []
    with fitz.open(str(path)) as pdf:
        if pdf.needs_pass and not pdf.authenticate(""):
            raise ExtractionError("PDF is password-protected")
        for page_no, page in enumerate(pdf, start=1):
            raw = page.get_text("text", sort=options.sort_pdf_blocks)
            blocks = [normalize_text(b, options.rtl_strategy) for b in re.split(r"\n\s*\n", raw)]
            blocks = [b for b in blocks if b.strip()]
            if blocks:
                sections.append(Section(f"Page {page_no}", blocks))
    if not sections:
        raise ExtractionError("no selectable text found; this may be a scanned PDF and needs OCR")
    return sections


def iter_shapes(shapes) -> Iterable:
    for shape in shapes:
        if MSO_SHAPE_TYPE is not None and shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(shape.shapes)
        else:
            yield shape


def shape_text(shape) -> list[str]:
    out = []
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        text = normalize_text(shape.text_frame.text)
        if text:
            out.append(text)
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = [normalize_text(cell.text).replace("\n", " ") for cell in row.cells]
            if any(cells):
                out.append(" | ".join(cells))
    return out


def extract_pptx(path: Path, options: Options) -> list[Section]:
    if Presentation is None:
        raise ExtractionError("python-pptx is not installed; run: pip install python-pptx")
    prs = Presentation(str(path))
    sections = []
    for slide_no, slide in enumerate(prs.slides, start=1):
        blocks = []
        for shape in iter_shapes(slide.shapes):
            blocks.extend(shape_text(shape))
        if blocks:
            sections.append(Section(f"Slide {slide_no}", blocks))
        if options.include_notes and slide.has_notes_slide:
            notes = normalize_text(slide.notes_slide.notes_text_frame.text)
            if notes:
                sections.append(Section(f"Slide {slide_no} — Speaker Notes", [notes]))
    if not sections:
        raise ExtractionError("no text found in any slide")
    return sections


def unique_path(path: Path, overwrite: bool) -> Path:
    if overwrite or not path.exists():
        return path
    for i in range(2, 1000):
        candidate = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not candidate.exists():
            return candidate
    raise ExtractionError("cannot generate unique output filename")


def write_txt(path: Path, src: Path, sections: list[Section], overwrite: bool) -> Path:
    out = unique_path(path, overwrite)
    lines = [src.stem, f"Source file: {src.name}", f"Extracted: {datetime.now():%Y-%m-%d %H:%M:%S}", ""]
    for section in sections:
        lines.extend([f"## {section.label}", ""])
        for block in section.blocks:
            lines.extend([display_text_for_plain_output(block), ""])
    out.write_text("\n".join(lines), encoding="utf-8")
    return out


def write_docx(path: Path, src: Path, sections: list[Section], overwrite: bool) -> Path:
    writer = DocxWriter(src.stem)
    writer.add_heading(src.stem)
    writer.add_metadata(f"Source file: {src.name}")
    writer.add_metadata(f"Extracted: {datetime.now():%Y-%m-%d %H:%M:%S}")
    for section in sections:
        writer.add_heading(section.label, level=2)
        for block in section.blocks:
            writer.add_block(block)
    out = unique_path(path, overwrite)
    writer.save(out)
    return out


def collect_files(input_path: Path) -> list[Path]:
    if input_path.is_file():
        return [input_path] if input_path.suffix.lower() in SUPPORTED_EXTENSIONS else []
    if not input_path.is_dir():
        raise ExtractionError(f"input path does not exist: {input_path}")
    return sorted(
        p for p in input_path.iterdir()
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_EXTENSIONS
    )


def process_file(src: Path, options: Options) -> FileResult:
    extractors: dict[str, Callable[[Path, Options], list[Section]]] = {
        ".pdf": extract_pdf,
        ".pptx": extract_pptx,
        ".pptm": extract_pptx,
    }
    sections = extractors[src.suffix.lower()](src, options)
    outputs = [write_txt(options.output_dir / f"{src.stem}.txt", src, sections, options.overwrite)]
    if not options.txt_only:
        outputs.append(write_docx(options.output_dir / f"{src.stem}.docx", src, sections, options.overwrite))
    return FileResult(src.name, True, len(sections), sum(len(b) for s in sections for b in s.blocks), outputs)


def setup_logging(output_dir: Path) -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s  %(levelname)-8s  %(message)s",
        handlers=[logging.StreamHandler(sys.stdout), logging.FileHandler(output_dir / "extraction_log.txt", encoding="utf-8")],
    )


def parse_args(argv: list[str]) -> Options:
    parser = argparse.ArgumentParser(description="Extract Persian/English text from PDF, PPTX and PPTM files.")
    parser.add_argument("--input", "-i", type=Path, default=DEFAULT_INPUT_DIR, help="Input file or directory.")
    parser.add_argument("--output", "-o", type=Path, default=DEFAULT_OUTPUT_DIR, help="Output directory.")
    parser.add_argument("--no-notes", action="store_true", help="Do not extract PowerPoint speaker notes.")
    parser.add_argument("--no-sort", action="store_true", help="Do not ask PyMuPDF to sort PDF text blocks.")
    parser.add_argument("--txt-only", action="store_true", help="Create only .txt files; useful if python-docx is unavailable.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite existing output files instead of creating numbered copies.")
    parser.add_argument("--rtl-strategy", choices=("auto", "reverse", "bidi", "none"), default="auto", help="Persian line repair strategy.")
    args = parser.parse_args(argv)
    return Options(args.input, args.output, not args.no_notes, not args.no_sort, args.txt_only, args.overwrite, args.rtl_strategy)


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if stream and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    options = parse_args(sys.argv[1:] if argv is None else argv)
    options.output_dir.mkdir(parents=True, exist_ok=True)
    setup_logging(options.output_dir)
    log = logging.getLogger("TextHarvesterV2")

    try:
        files = collect_files(options.input_path)
    except ExtractionError as exc:
        log.error("%s", exc)
        return 1
    if not files:
        log.warning("No supported files found. Supported extensions: %s", ", ".join(sorted(SUPPORTED_EXTENSIONS)))
        return 0

    log.info("TextHarvester v2 started")
    log.info("Input: %s", options.input_path)
    log.info("Output: %s", options.output_dir)
    start = time.perf_counter()
    results = []
    for index, src in enumerate(files, start=1):
        log.info("[%d/%d] Processing %s", index, len(files), src.name)
        try:
            result = process_file(src, options)
            log.info("Extracted %d sections, %d characters -> %s", result.sections, result.chars, ", ".join(str(p.name) for p in result.outputs or []))
        except Exception as exc:
            result = FileResult(src.name, False, error=f"{type(exc).__name__}: {exc}")
            log.exception("FAILED: %s", src.name)
        results.append(result)

    ok = [r for r in results if r.ok]
    log.info("Done: %d/%d files extracted in %.1fs", len(ok), len(results), time.perf_counter() - start)
    return 0 if len(ok) == len(results) else 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print("\nInterrupted by user.")
        raise SystemExit(130)
