#!/usr/bin/env python3
"""Unzip an artifact/log archive and print a chosen member (or listing)."""
import sys
import zipfile

src = sys.argv[1]
dest = sys.argv[2] if len(sys.argv) > 2 else "art"
member = sys.argv[3] if len(sys.argv) > 3 else None
with zipfile.ZipFile(src) as z:
    z.extractall(dest)
    print("members:", z.namelist())
if member:
    with open(f"{dest}/{member}", encoding="utf-8", errors="replace") as f:
        print(f.read())
