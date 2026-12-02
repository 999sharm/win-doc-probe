#!/usr/bin/env python3
"""Summarise jobs of a run: name, status, conclusion, duration, per-step conclusions."""
import sys

from gh import call

run_id = sys.argv[1]
code, d = call("GET", f"/repos/999sharm/win-doc-probe/actions/runs/{run_id}/jobs")
print("http", code)
if not isinstance(d, dict):
    print(d)
    sys.exit(1)
for j in d["jobs"]:
    print(f"\nJOB {j['name']}: {j['status']}/{j['conclusion']} {j['started_at']} -> {j['completed_at']}")
    for s in j["steps"]:
        print(f"   [{s['conclusion']}] {s['name']}  {s['started_at']} -> {s['completed_at']}")
