"""Recalculate the workbook with LibreOffice so its formulas have values.

openpyxl writes formulas but never evaluates them, so every figure this project
claims has to be produced by a real spreadsheet engine before it can be compared
against the analysis. LibreOffice will not recalculate an .xlsx on load unless it
is told to: OOXMLRecalcMode 0 means "always recalculate", and it lives in the
user profile, not on the command line. The profile is therefore built fresh in a
temp directory, that one setting is written into it, and the conversion runs
against it, so nothing on this machine's own LibreOffice profile is touched.

Usage:  python tools/recalc_workbook.py
Writes: workbook/recalculated.xlsx
"""
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(HERE, "workbook", "savannah-mart-performance-2026.xlsx")
OUTDIR = os.path.join(HERE, "workbook")
OUT = os.path.join(OUTDIR, "recalculated.xlsx")

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"

ITEM = ('<item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
        '<prop oor:name="OOXMLRecalcMode" oor:op="fuse">'
        '<value>0</value></prop></item>')


def build_profile(root: str) -> str:
    prof = os.path.join(root, "profile")
    os.makedirs(prof, exist_ok=True)
    # One throwaway launch creates registrymodifications.xcu.
    subprocess.run([SOFFICE, "-env:UserInstallation=file:///" + prof.replace("\\", "/"),
                    "--headless", "--terminate_after_init"],
                   capture_output=True, timeout=300)
    cfg = os.path.join(prof, "user", "registrymodifications.xcu")
    if not os.path.exists(cfg):
        raise SystemExit("REFUSED: LibreOffice did not create %s" % cfg)
    text = open(cfg, encoding="utf-8").read()
    if "OOXMLRecalcMode" not in text:
        text = text.replace("</oor:items>", ITEM + "</oor:items>")
        open(cfg, "w", encoding="utf-8").write(text)
    if "OOXMLRecalcMode" not in open(cfg, encoding="utf-8").read():
        raise SystemExit("REFUSED: OOXMLRecalcMode could not be written into the profile")
    return prof


def main() -> int:
    if not os.path.exists(SRC):
        print("MISSING %s — run tools/build_workbook.py first" % SRC, file=sys.stderr)
        return 2
    if not os.path.exists(SOFFICE):
        print("MISSING %s — LibreOffice is not installed where this script expects it"
              % SOFFICE, file=sys.stderr)
        return 3
    root = tempfile.mkdtemp(prefix="lo-recalc-")
    try:
        prof = build_profile(root)
        env_url = "file:///" + prof.replace("\\", "/")
        if os.path.exists(OUT):
            os.remove(OUT)
        # Convert into the temp dir: --outdir OUTDIR would make LibreOffice write
        # its output over the source file, since it names output after the input.
        stage = os.path.join(root, "out")
        os.makedirs(stage, exist_ok=True)
        p = subprocess.run([SOFFICE, "-env:UserInstallation=" + env_url, "--headless",
                            "--norestore", "--convert-to", "xlsx", "--outdir", stage, SRC],
                           capture_output=True, text=True, timeout=3000)
        print((p.stdout or "").strip())
        print((p.stderr or "").strip()[:600])
        print("rc=%d" % p.returncode)
    except Exception:
        shutil.rmtree(root, ignore_errors=True)
        raise
    # LibreOffice names its output after the input file.
    produced = os.path.join(root, "out", os.path.basename(SRC))
    if not os.path.exists(produced):
        print("REFUSED: no recalculated file was produced", file=sys.stderr)
        return 4
    if os.path.exists(OUT):
        os.remove(OUT)
    shutil.move(produced, OUT)
    shutil.rmtree(root, ignore_errors=True)
    print("wrote %s (%s bytes)" % (os.path.relpath(OUT, HERE),
                                   "{:,}".format(os.path.getsize(OUT))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
