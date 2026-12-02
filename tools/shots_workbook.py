"""Export the workbook to PDF and cut the evidence screenshots out of it.

The screenshots have to show the finished workbook as a spreadsheet application
renders it, not a reconstruction, so the PDF is produced by LibreOffice from
workbook/recalculated.xlsx (the same file the reconciliation grades, with its
calculated values and its charts) and each sheet's page is rendered to PNG with
PyMuPDF. Pages are matched to sheets by the title text printed on them, and the
longest match wins, because the Read me sheet carries an index that names every
other sheet.

Usage:  python tools/shots_workbook.py
Writes: evidence/workbook.pdf, shots/P4-*.png
"""
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

import fitz

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(HERE, "workbook", "recalculated.xlsx")
SHOTS = os.path.join(HERE, "shots")
PDF = os.path.join(HERE, "evidence", "workbook.pdf")
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"

SHEETS = [
    ("read-me", "Twelve months of transaction data, cleaned"),
    ("dashboard", "Savannah Mart — trading performance"),
    ("kpis", "Key performance indicators"),
    ("monthly", "Revenue and profit by month"),
    ("category", "Product category performance"),
    ("location", "Outlet and city performance"),
    ("channel", "Sales channel performance"),
    ("products", "Product performance and concentration"),
    ("quality", "Data quality: what arrived"),
    ("dictionary", "Permitted values"),
    ("methodology", "What was done"),
    ("findings", "Check it on"),
    ("recommendations", "Why the data supports it"),
    ("transactions", "Revenue as cleaned"),
]


def to_pdf() -> int:
    root = tempfile.mkdtemp(prefix="lo-pdf-")
    try:
        prof = os.path.join(root, "profile")
        os.makedirs(prof, exist_ok=True)
        subprocess.run([SOFFICE, "-env:UserInstallation=file:///" + prof.replace("\\", "/"),
                        "--headless", "--terminate_after_init"], capture_output=True, timeout=300)
        out = os.path.join(root, "out")
        os.makedirs(out, exist_ok=True)
        p = subprocess.run([SOFFICE, "-env:UserInstallation=file:///" + prof.replace("\\", "/"),
                            "--headless", "--norestore", "--convert-to", "pdf",
                            "--outdir", out, SRC], capture_output=True, text=True, timeout=1800)
        print((p.stdout or "").strip()[:300])
        produced = os.path.join(out, os.path.splitext(os.path.basename(SRC))[0] + ".pdf")
        if not os.path.exists(produced):
            print("REFUSED: LibreOffice produced no PDF (rc=%d)" % p.returncode, file=sys.stderr)
            return 4
        os.makedirs(os.path.dirname(PDF), exist_ok=True)
        if os.path.exists(PDF):
            os.remove(PDF)
        shutil.move(produced, PDF)
    finally:
        shutil.rmtree(root, ignore_errors=True)
    return 0


def main() -> int:
    if not os.path.exists(SRC):
        print("MISSING %s — run tools/recalc_workbook.py first" % SRC, file=sys.stderr)
        return 2
    rc = to_pdf()
    if rc:
        return rc
    print("pdf: %s (%s bytes)" % (os.path.relpath(PDF, HERE),
                                   "{:,}".format(os.path.getsize(PDF))))
    doc = fitz.open(PDF)
    print("pages: %d" % doc.page_count)
    os.makedirs(SHOTS, exist_ok=True)

    assigned = {}
    for i in range(doc.page_count):
        text = doc[i].get_text()
        hits = [(len(needle), slug) for slug, needle in SHEETS
                if needle in text and slug not in assigned]
        if hits:
            assigned[max(hits)[1]] = i

    missing = [slug for slug, _ in SHEETS if slug not in assigned]
    written = []
    for slug, _needle in SHEETS:
        if slug not in assigned:
            continue
        page = doc[assigned[slug]]
        pix = page.get_pixmap(matrix=fitz.Matrix(2.2, 2.2))
        path = os.path.join(SHOTS, "P4-%s.png" % slug)
        pix.save(path)
        digest = hashlib.sha256(open(path, "rb").read()).hexdigest()[:16]
        written.append((slug, assigned[slug] + 1, pix.width, pix.height,
                        os.path.getsize(path), digest))
    doc.close()

    print()
    print("%-16s %6s %10s %10s  %s" % ("sheet", "page", "px", "bytes", "sha16"))
    for slug, page, w, h, size, digest in written:
        print("%-16s %6d %5dx%-4d %10s  %s" % (slug, page, w, h,
                                               "{:,}".format(size), digest))
    dupes = len(written) - len(set(x[5] for x in written))
    tiny = [x[0] for x in written if x[4] < 30000]
    print()
    print("captured %d of %d sheets, duplicate images: %d, suspiciously small: %s"
          % (len(written), len(SHEETS), dupes, tiny or "none"))
    if missing:
        print("MISSING pages for: %s" % ", ".join(missing))
    ok = not missing and dupes == 0 and not tiny
    print("RESULT: %s" % ("PASS" if ok else "FAIL"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
