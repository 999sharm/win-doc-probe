#!/usr/bin/env python3
"""Verify a docx->pdf conversion result (page count, text layer)."""
import glob
import json
import os
import sys

from pypdf import PdfReader

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

pdfs = glob.glob("out/*.pdf")
res = {"pdfs": []}
for p in pdfs:
    r = PdfReader(p)
    text = "\n".join((pg.extract_text() or "") for pg in r.pages)
    res["pdfs"].append({
        "file": os.path.basename(p),
        "bytes": os.path.getsize(p),
        "pages": len(r.pages),
        "chars": len(text),
        "head": text.strip()[:200],
    })
res["ok"] = bool(res["pdfs"]) and all(x["pages"] >= 1 and x["chars"] > 100 for x in res["pdfs"])
with open("out/pdf_check.json", "w", encoding="utf-8") as f:
    json.dump(res, f, ensure_ascii=False, indent=2)
print(json.dumps(res, ensure_ascii=False, indent=2))
sys.exit(0 if res["ok"] else 1)
