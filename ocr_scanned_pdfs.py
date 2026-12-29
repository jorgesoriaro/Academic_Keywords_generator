#!/usr/bin/env python3
"""
ocr_scanned_pdfs.py

Makes scanned PDFs readable for keyword_generator.py: pages that are only
images get an invisible text layer (OCR), so the PDF looks the same but its
text can be selected, searched and extracted.

- Works offline. It needs the free Tesseract OCR program (see README).
- Only PDFs that need it are touched. Pages that already have text are copied
  unchanged; only image-only pages are recognised.
- Your original files are kept: they are moved to a folder called
  "scanned_originals" and the readable version takes their place.

Usage
-----
    python ocr_scanned_pdfs.py                  # checks every PDF in ./pdfs
    python ocr_scanned_pdfs.py my_folder
    python ocr_scanned_pdfs.py one_paper.pdf
    python ocr_scanned_pdfs.py --check          # only list the PDFs that need OCR
    python ocr_scanned_pdfs.py -o ocr_output    # write there, leave the input folder as it is
"""

from __future__ import annotations

import argparse
import io
import os
import re
import shutil
import sys
from pathlib import Path

try:
    import pypdfium2 as pdfium
    import pytesseract
    from pypdf import PdfReader, PdfWriter
except ImportError as exc:  # pragma: no cover
    sys.exit(
        f"Missing library ({exc.name}). Install the OCR requirements first:\n"
        "    pip install -r requirements-ocr.txt"
    )

__author__ = "Jorge Soria Ruiz-Ogarrio, Carlos Estévez-Mendoza, Miguel Martín Parra"
__license__ = "MIT"
# If you use this script or its results, cite it: see README.md and CITATION.cff.

# ---- Settings you may want to change ------------------------------------
LANGUAGE = "eng"             # Tesseract language; "eng+fra" reads English and French
DPI = 300                    # scan resolution used for recognition (200 is faster, 300 more exact)
MIN_CHARS_PER_PAGE = 50      # a page with fewer readable letters counts as an image-only page
MIN_SHARE_OF_PAGES = 0.3     # a PDF is processed when at least this share of its pages is image-only
ORIGINALS_FOLDER = "scanned_originals"
WINDOWS_TESSERACT = [
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
]
# -------------------------------------------------------------------------


def find_tesseract(explicit: str | None) -> None:
    """Point pytesseract at the Tesseract program or stop with instructions."""
    candidates = [explicit] if explicit else []
    candidates += [shutil.which("tesseract")] + WINDOWS_TESSERACT
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            pytesseract.pytesseract.tesseract_cmd = str(candidate)
            try:
                pytesseract.get_tesseract_version()
                return
            except Exception:
                continue
    sys.exit(
        "Tesseract OCR was not found.\n"
        "Windows: install it from https://github.com/UB-Mannheim/tesseract/wiki (keep the default\n"
        "folder), then run this script again. If you installed it somewhere else, pass the path:\n"
        '    python ocr_scanned_pdfs.py --tesseract "D:\\Tools\\Tesseract-OCR\\tesseract.exe"'
    )


def image_only_pages(path: Path) -> tuple:
    """Return (page numbers without text, total pages)."""
    document = pdfium.PdfDocument(str(path))
    try:
        empty = []
        for number in range(len(document)):
            page = document[number]
            text_page = page.get_textpage()
            # Only letters inside real words count. Some scans carry a stamp or
            # overlay whose text cannot be decoded (control characters, loose
            # symbols); that must not make the page look like a text page.
            words = re.findall(r"[^\W\d_]{2,}", text_page.get_text_range())
            characters = sum(len(word) for word in words)
            text_page.close()
            page.close()
            if characters < MIN_CHARS_PER_PAGE:
                empty.append(number)
        return empty, len(document)
    finally:
        document.close()


def needs_ocr(empty: list, total: int) -> bool:
    return total > 0 and len(empty) >= max(1, MIN_SHARE_OF_PAGES * total)


def ocr_pdf(source: Path, target: Path, empty: list, language: str) -> int:
    """Write `target`: text pages copied from `source`, image-only pages recognised.
    Returns the number of characters recognised."""
    reader = PdfReader(str(source))
    writer = PdfWriter()
    document = pdfium.PdfDocument(str(source))
    recognised = 0
    try:
        for number in range(len(document)):
            if number not in empty:
                writer.add_page(reader.pages[number])
                continue
            page = document[number]
            image = page.render(scale=DPI / 72).to_pil().convert("L")
            page.close()
            original = reader.pages[number]
            upright = not (original.get("/Rotate") or 0) % 360
            # Upright pages keep their original image and only receive an invisible
            # text layer (small file). Rotated pages are rebuilt from the rendering.
            config = f"--dpi {DPI}" + (" -c textonly_pdf=1" if upright else "")
            pdf_bytes = pytesseract.image_to_pdf_or_hocr(image, lang=language, extension="pdf", config=config)
            ocr_page = PdfReader(io.BytesIO(pdf_bytes)).pages[0]
            recognised += len((ocr_page.extract_text() or "").strip())
            if upright:
                original.merge_page(ocr_page)
                writer.add_page(original)
            else:
                writer.add_page(ocr_page)
            print(f"      page {number + 1}/{len(document)}", end="\r", flush=True)
    finally:
        document.close()
    if reader.metadata:
        try:
            writer.add_metadata({k: str(v) for k, v in reader.metadata.items() if isinstance(v, str)})
        except Exception:
            pass
    temporary = target.with_suffix(".tmp")
    with open(temporary, "wb") as handle:
        writer.write(handle)
    temporary.replace(target)
    return recognised


def main() -> None:
    parser = argparse.ArgumentParser(description="Add a text layer (OCR) to scanned PDFs.")
    parser.add_argument("input", nargs="?", default="pdfs", help="folder with PDFs, or one PDF (default: pdfs)")
    parser.add_argument("-o", "--output", help="write the readable PDFs to this folder and leave the input untouched")
    parser.add_argument("-l", "--language", default=LANGUAGE, help=f"Tesseract language (default: {LANGUAGE})")
    parser.add_argument("--check", action="store_true", help="only list the PDFs that need OCR")
    parser.add_argument("--tesseract", help="full path of tesseract.exe, if it is not found automatically")
    args = parser.parse_args()

    source = Path(args.input)
    if source.is_file():
        pdfs, folder = [source], source.parent
    elif source.is_dir():
        pdfs = sorted((p for p in source.iterdir() if p.suffix.lower() == ".pdf"), key=lambda p: p.name.lower())
        folder = source
    else:
        sys.exit(f"Input not found: {source}")
    if not pdfs:
        sys.exit(f"No PDF files found in {source}")

    print(f"Checking {len(pdfs)} PDF file(s) ...")
    todo = []
    for pdf in pdfs:
        try:
            empty, total = image_only_pages(pdf)
        except Exception as exc:
            print(f"  could not open {pdf.name} ({type(exc).__name__})")
            continue
        if needs_ocr(empty, total):
            todo.append((pdf, empty, total))
            print(f"  needs OCR: {pdf.name} ({len(empty)} of {total} pages without text)")
    if not todo:
        print("All PDFs already contain text. Nothing to do.")
        return
    if args.check:
        print(f"{len(todo)} PDF(s) need OCR. Run again without --check to convert them.")
        return

    find_tesseract(args.tesseract)
    if args.language.split("+")[0] not in pytesseract.get_languages(config=""):
        sys.exit(f'Tesseract has no language data for "{args.language}". Install it or choose another with -l.')

    output = Path(args.output) if args.output else None
    originals = folder / ORIGINALS_FOLDER
    (output or originals).mkdir(parents=True, exist_ok=True)

    done = 0
    for number, (pdf, empty, total) in enumerate(todo, start=1):
        print(f"[{number}/{len(todo)}] {pdf.name}")
        try:
            if output:
                target = output / pdf.name
                characters = ocr_pdf(pdf, target, empty, args.language)
            else:
                kept = originals / pdf.name
                if kept.exists():
                    print("      skipped: an original with this name is already in " + ORIGINALS_FOLDER)
                    continue
                target = pdf.with_name(pdf.stem + ".ocr.tmp")
                characters = ocr_pdf(pdf, target, empty, args.language)
                shutil.move(str(pdf), str(kept))   # keep the original
                target.replace(pdf)                # readable version under the original name
            done += 1
            note = "" if characters >= 200 else "  (very little text recognised: check the scan quality)"
            print(f"      done, {characters} characters recognised{note}")
        except Exception as exc:
            print(f"      failed ({type(exc).__name__}: {exc})")
    where = output if output else f"{folder} (originals moved to {originals})"
    print(f"Finished. {done} of {len(todo)} PDF(s) converted. Readable versions are in {where}.")


if __name__ == "__main__":
    main()
