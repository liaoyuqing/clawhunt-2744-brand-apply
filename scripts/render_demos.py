# -*- coding: utf-8 -*-
"""Render the demo documents to PDF (with refreshed tables of contents) and
rasterise a few pages to PNG for the acceptance screenshots.

Usage:

    python scripts/render_demos.py

Set LIBREOFFICE_HOME when LibreOffice is not installed in a default place.
The PDF pages land in build/pdf/, the PNG pages in build/pages/.
"""
import glob
import os
import socket
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILD = os.path.join(ROOT, "build")
PDF_DIR = os.path.join(BUILD, "pdf")
PAGES = os.path.join(BUILD, "pages")
PORT = 2002

CANDIDATES = [
    os.environ.get("LIBREOFFICE_HOME", ""),
    r"C:\Program Files\LibreOffice",
    r"C:\Program Files (x86)\LibreOffice",
    "/usr/lib/libreoffice",
    "/Applications/LibreOffice.app/Contents",
]


def office_home():
    for base in CANDIDATES:
        if not base:
            continue
        exe = os.path.join(base, "program", "soffice.exe")
        if os.path.exists(exe):
            return base
    raise SystemExit("LibreOffice not found; set LIBREOFFICE_HOME")


def wait_for_port(port, timeout=90):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=2):
                return True
        except OSError:
            time.sleep(1)
    return False


def main():
    home = office_home()
    soffice = os.path.join(home, "program", "soffice.exe")
    py = os.path.join(home, "program", "python.exe")
    if not os.path.exists(py):
        py = sys.executable
    os.makedirs(PDF_DIR, exist_ok=True)
    os.makedirs(PAGES, exist_ok=True)

    profile = os.path.join(BUILD, "lo-profile")
    os.makedirs(profile, exist_ok=True)
    accept = "socket,host=127.0.0.1,port=%d;urp;StarOffice.ServiceManager" % PORT
    proc = subprocess.Popen(
        [soffice, "--headless", "--norestore", "--nologo", "--nodefault",
         "-env:UserInstallation=file:///" + profile.replace("\\", "/"),
         "--accept=" + accept],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        if not wait_for_port(PORT):
            raise SystemExit("LibreOffice did not open its UNO socket")
        pairs = []
        for docx in sorted(glob.glob(os.path.join(ROOT, "demo", "*.docx"))):
            pdf = os.path.join(PDF_DIR, os.path.splitext(os.path.basename(docx))[0] + ".pdf")
            pairs.extend([docx, pdf])
        cmd = [py, os.path.join(ROOT, "scripts", "uno_export.py"), str(PORT)] + pairs
        subprocess.check_call(cmd)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=30)
        except subprocess.TimeoutExpired:
            proc.kill()

    import fitz

    for pdf in sorted(glob.glob(os.path.join(PDF_DIR, "*.pdf"))):
        stem = os.path.splitext(os.path.basename(pdf))[0]
        doc = fitz.open(pdf)
        print("%s: %d pages" % (stem, doc.page_count))
        for index in range(doc.page_count):
            page = doc.load_page(index)
            pix = page.get_pixmap(dpi=110)
            out = os.path.join(PAGES, "%s-p%d.png" % (stem, index + 1))
            pix.save(out)
            print("  page %d -> %s" % (index + 1, os.path.relpath(out, ROOT)))
        doc.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
