#!/usr/bin/env python3
"""Compare two PDFs produced from the same docx: pages, text length, fonts embedded."""
import sys

from pypdf import PdfReader

for p in sys.argv[1:]:
    r = PdfReader(p)
    fonts = set()
    for page in r.pages:
        res = page.get("/Resources")
        if res and "/Font" in res:
            for name, ref in res["/Font"].items():
                obj = ref.get_object()
                bf = obj.get("/BaseFont")
                fonts.add(str(bf))
    text = "".join((pg.extract_text() or "") for pg in r.pages)
    print(p, "pages=", len(r.pages), "chars=", len(text), "fonts=", sorted(fonts))
