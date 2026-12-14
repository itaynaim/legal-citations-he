#!/usr/bin/env python3
"""preview.py — turn the finished .docx into a PDF, and into pictures of the footnotes when possible.

Usage: python3 preview.py OUT.docx OUT_DIR

Optional check. It uses LibreOffice (or Microsoft Word on Windows / Mac, opened by the user) only to look
at the result; the footnotes themselves never depend on it. Without LibreOffice it says so and exits 0.
Pictures need the PyMuPDF package; without it, read the PDF itself.
"""
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # "python -I" hides the folder of the script
from docx_cite import run_cli  # noqa: E402

CANDIDATES = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]
CONVERT_TIMEOUT_SECONDS = 180
ZOOM = 2.0


def find_soffice():
    for name in ("soffice", "libreoffice"):
        if shutil.which(name):
            return shutil.which(name)
    return next((c for c in CANDIDATES if os.path.exists(c)), None)


def to_pdf(soffice, docx, out_dir):
    with tempfile.TemporaryDirectory() as profile:  # own profile: works while LibreOffice is open
        cmd = [soffice, "-env:UserInstallation=" + pathlib.Path(profile).as_uri(),
               "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx]
        try:
            r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=CONVERT_TIMEOUT_SECONDS)
            log = r.stdout.decode("utf-8", "replace")
        except (OSError, subprocess.TimeoutExpired) as e:
            log = str(e)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(docx))[0] + ".pdf")
    return (pdf if os.path.exists(pdf) else None), log


def crop_footnotes(pdf, out_dir):
    """One PNG per page that has footnotes (the area below the separator line). None without PyMuPDF."""
    try:
        import fitz
    except ImportError:
        return None
    made = []
    for i, page in enumerate(fitz.open(pdf)):
        lines = [d["rect"] for d in page.get_drawings()
                 if d.get("rect") and d["rect"].height < 2 and 100 < d["rect"].width < 300]
        if lines:
            clip = fitz.Rect(page.rect.x0, min(r.y0 for r in lines) - 6, page.rect.x1, page.rect.y1)
            name = os.path.join(out_dir, "footnotes_p%02d.png" % (i + 1))
            page.get_pixmap(matrix=fitz.Matrix(ZOOM, ZOOM), clip=clip).save(name)
            made.append(name)
    return made


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    docx, out_dir = sys.argv[1], sys.argv[2]
    if not os.path.isfile(docx):
        raise ValueError("file not found: %s" % docx)
    os.makedirs(out_dir, exist_ok=True)
    soffice = find_soffice()
    if not soffice:
        print("SKIPPED: LibreOffice is not installed, so there is no picture of the pages. "
              "Run verify_docx.py, and ask the user to open the file in Word and look at two or three pages.")
        return
    pdf, log = to_pdf(soffice, docx, out_dir)
    if not pdf:
        print("SKIPPED: LibreOffice could not convert the file. Run verify_docx.py and ask the user to look at it "
              "in Word. Details: %s" % log.strip()[-300:])
        return
    print("PDF: %s" % pdf)
    pictures = crop_footnotes(pdf, out_dir)
    if pictures is None:
        print("No pictures (PyMuPDF is not installed); read the PDF instead.")
    else:
        print("%d pictures of footnote areas: %s" % (len(pictures), ", ".join(os.path.basename(p) for p in pictures)))


if __name__ == "__main__":
    run_cli(main)
