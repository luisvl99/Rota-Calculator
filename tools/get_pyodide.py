#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Downloads what the web page runs on into web/vendor/: Python for the browser
(Pyodide) and openpyxl.  Once is enough.  .github/workflows/pages.yml does the
same before publishing, so the page is served whole from one place and asks
nothing of any other site.

The versions are pinned by their hash.  A file that is not, byte for byte, the
one the page was tested with stops this script instead of reaching anybody.  To
raise a version, change its address and its hash here and try the page.
"""
import hashlib
import io
import os
import sys
import tarfile
import urllib.request

VENDOR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                      "web", "vendor")
PYPI = "https://files.pythonhosted.org/packages/"
FILES = (                                   # (address, sha256, what to keep)
    ("https://registry.npmjs.org/pyodide/-/pyodide-0.29.3.tgz",
     "924f3167d6bf5e553bda392615eaa82edd82a9cffc32a1cc49853a926b148c5c",
     ("pyodide.js", "pyodide.asm.js", "pyodide.asm.wasm", "python_stdlib.zip",
      "pyodide-lock.json")),
    (PYPI + "c0/da/977ded879c29cbd04de313843e76868e6e13408a94ed6b987245dc7c8506/"
     "openpyxl-3.1.5-py2.py3-none-any.whl",
     "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2",
     "openpyxl.whl"),
    (PYPI + "c1/8b/5fe2cc11fee489817272089c4203e679c63b570a5aaeb18d852ae3cbba6a/"
     "et_xmlfile-2.0.0-py3-none-any.whl",
     "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa",
     "et_xmlfile.whl"),
)


def keep(name, data):
    with open(os.path.join(VENDOR, name), "wb") as f:
        f.write(data)
    print("   %-18s %5.1f MB" % (name, len(data) / 1e6))


def main():
    os.makedirs(VENDOR, exist_ok=True)
    for address, expected, what in FILES:
        print(address)
        with urllib.request.urlopen(address) as r:
            data = r.read()
        found = hashlib.sha256(data).hexdigest()
        if found != expected:
            sys.exit("This is not the file the page was tested with.\n"
                     "   expected %s\n   found    %s" % (expected, found))
        if isinstance(what, str):
            keep(what, data)
            continue
        with tarfile.open(fileobj=io.BytesIO(data)) as package:
            for name in what:
                keep(name, package.extractfile("package/" + name).read())


if __name__ == "__main__":
    main()
