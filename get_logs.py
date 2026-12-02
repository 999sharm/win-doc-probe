#!/usr/bin/env python3
"""Download an Actions run log zip and print the failing tail of each job log."""
import io
import sys
import zipfile

from gh import call

run_id = sys.argv[1]
out = sys.argv[2] if len(sys.argv) > 2 else "run_logs.zip"
code, data = call("GET", f"/repos/999sharm/win-doc-probe/actions/runs/{run_id}/logs", raw=True, accept="application/vnd.github+json")
print("http", code, "bytes", len(data) if isinstance(data, bytes) else data)
if code == 200:
    with open(out, "wb") as f:
        f.write(data)
    z = zipfile.ZipFile(io.BytesIO(data))
    for n in z.namelist():
        if not n.endswith(".txt"):
            continue
        txt = z.read(n).decode("utf-8", "replace")
        print("=" * 30, n, len(txt))
        lines = txt.splitlines()
        print("\n".join(lines[-60:]))
