# -*- coding: utf-8 -*-
"""LibreOffice side helper: open a .docx, refresh every index (table of
contents), recalculate fields and export a PDF.

Run it with the Python that ships with LibreOffice, because it needs the
bundled 'uno' module:

    "<LIBREOFFICE_HOME>/program/python.exe" scripts/uno_export.py <port> \
        <input.docx> <output.pdf> [<input.docx> <output.pdf> ...]

The office instance must already be listening on <port> (see
scripts/render_demos.py, which starts it for you).
"""
import os
import sys
import time

import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    item = PropertyValue()
    item.Name = name
    item.Value = value
    return item


def connect(port, tries=60, delay=1.0):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local)
    url = "uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port
    last = None
    for _ in range(tries):
        try:
            return resolver.resolve(url)
        except Exception as exc:  # office not ready yet
            last = exc
            time.sleep(delay)
    raise RuntimeError("cannot connect to LibreOffice on port %d: %s" % (port, last))


def refresh(document):
    """Update every index and every text field, then let the model settle."""
    indexes = document.getDocumentIndexes()
    for _ in range(2):
        if hasattr(document, "refresh"):
            document.refresh()
        if hasattr(document, "calculateAll"):
            document.calculateAll()
        for i in range(indexes.getCount()):
            indexes.getByIndex(i).update()


def export(ctx, src, dst):
    desktop = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.frame.Desktop", ctx)
    url = uno.systemPathToFileUrl(os.path.abspath(src))
    document = desktop.loadComponentFromURL(url, "_blank", 0, (prop("Hidden", True),))
    if document is None:
        raise RuntimeError("cannot open %s" % src)
    try:
        refresh(document)
        out = uno.systemPathToFileUrl(os.path.abspath(dst))
        document.storeToURL(out, (prop("FilterName", "writer_pdf_Export"),))
    finally:
        document.close(True)


def main(argv):
    if len(argv) < 3 or (len(argv) - 1) % 2:
        raise SystemExit(__doc__)
    port = int(argv[0])
    ctx = connect(port)
    pairs = list(zip(argv[1::2], argv[2::2]))
    for src, dst in pairs:
        export(ctx, src, dst)
        print("exported %s -> %s" % (os.path.basename(src), os.path.basename(dst)))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
