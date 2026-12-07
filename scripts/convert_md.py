# -*- coding: utf-8 -*-
"""Convert samples/sample.md to demo/pandoc-sample.docx with pandoc and the
template reference document.

Usage: python scripts/convert_md.py [--input samples/sample.md] [--output demo/pandoc-sample.docx]

pandoc is looked up in this order: the PANDOC environment variable, the PATH,
then the copy bundled with the pypandoc package.
"""
import argparse
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def find_pandoc():
    env = os.environ.get("PANDOC")
    if env and os.path.exists(env):
        return env
    found = shutil.which("pandoc")
    if found:
        return found
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except Exception:
        pass
    raise SystemExit("pandoc not found; install it or set the PANDOC variable")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default=os.path.join(ROOT, "samples", "sample.md"))
    parser.add_argument("--output", default=os.path.join(ROOT, "demo", "pandoc-sample.docx"))
    parser.add_argument("--reference", default=os.path.join(ROOT, "templates", "reference.docx"))
    args = parser.parse_args()

    pandoc = find_pandoc()
    version = subprocess.check_output([pandoc, "--version"], text=True).splitlines()[0]
    print("pandoc: %s (%s)" % (os.path.basename(pandoc), version))
    os.makedirs(os.path.dirname(args.output), exist_ok=True)
    cmd = [
        pandoc,
        os.path.basename(args.input),
        "--reference-doc=" + args.reference,
        "--from=markdown",
        "--to=docx",
        "-o", args.output,
    ]
    def shorter(item):
        if os.path.isabs(item):
            return os.path.relpath(item, ROOT)
        if item.startswith("--") and "=" in item:
            flag, value = item.split("=", 1)
            if os.path.isabs(value):
                return flag + "=" + os.path.relpath(value, ROOT)
        return item

    shown = [os.path.basename(cmd[0]), os.path.basename(args.input)] + [
        shorter(item) for item in cmd[2:]
    ]
    print("command: pandoc %s" % " ".join(shown[1:]))
    # pandoc resolves relative image paths against the working directory,
    # so run it from the directory that holds the Markdown source.
    result = subprocess.run(cmd, capture_output=True, text=True,
                            cwd=os.path.dirname(os.path.abspath(args.input)))
    if result.stdout.strip():
        print(result.stdout.strip())
    if result.returncode != 0:
        print(result.stderr.strip())
        return result.returncode
    print("output: %s (%d bytes)" % (os.path.relpath(args.output, ROOT),
                                     os.path.getsize(args.output)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
