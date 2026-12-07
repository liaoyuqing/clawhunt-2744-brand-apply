# -*- coding: utf-8 -*-
"""Convert .docx files to PDF with a refreshed table of contents.

Starts a headless LibreOffice, hands the files to scripts/uno_export.py (which
runs on the LibreOffice Python and can therefore import uno), then stops the
office again.

Usage:

    python scripts/lo_convert.py <input.docx> <output.pdf> [more pairs...]

Set LIBREOFFICE_HOME when LibreOffice is not installed in a default place.
"""
import os
import socket
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILD = os.path.join(ROOT, "build")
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
        if os.path.exists(os.path.join(base, "program", "soffice.exe")):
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


def convert(pairs, port=PORT):
    home = office_home()
    soffice = os.path.join(home, "program", "soffice.exe")
    py = os.path.join(home, "program", "python.exe")
    if not os.path.exists(py):
        py = sys.executable
    profile = os.path.join(BUILD, "lo-profile")
    os.makedirs(profile, exist_ok=True)
    accept = "socket,host=127.0.0.1,port=%d;urp;StarOffice.ServiceManager" % port
    proc = subprocess.Popen(
        [soffice, "--headless", "--norestore", "--nologo", "--nodefault",
         "-env:UserInstallation=file:///" + profile.replace("\\", "/"),
         "--accept=" + accept],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        if not wait_for_port(port):
            raise SystemExit("LibreOffice did not open its UNO socket")
        flat = []
        for src, dst in pairs:
            os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
            flat.extend([src, dst])
        cmd = [py, os.path.join(ROOT, "scripts", "uno_export.py"), str(port)] + flat
        subprocess.check_call(cmd)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=30)
        except subprocess.TimeoutExpired:
            proc.kill()
    return pairs


def main(argv):
    if len(argv) < 2 or len(argv) % 2:
        raise SystemExit(__doc__)
    pairs = list(zip(argv[0::2], argv[1::2]))
    for src, dst in convert(pairs):
        print("pdf %s" % os.path.basename(dst))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
