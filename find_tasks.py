#!/usr/bin/env python3
"""Find board tasks that need Windows/Office/VBA/1C — to ground the 'real tasks' list."""
import sqlite3

db = sqlite3.connect("file:/opt/data/kanban.db?mode=ro", uri=True)
cols = [r[1] for r in db.execute("PRAGMA table_info(tasks)")]
print("cols:", cols[:12])
q = """
select id, status, substr(title,1,120)
from tasks
where lower(title||' '||coalesce(body,'')) like ? or lower(title||' '||coalesce(body,'')) like ?
   or lower(title||' '||coalesce(body,'')) like ? or lower(title||' '||coalesce(body,'')) like ?
order by created_at desc limit 40
"""
for kw in (["%excel%", "%vba%", "%1с%", "%windows%"],):
    rows = db.execute(q, kw).fetchall()
    print("found", len(rows))
    for r in rows:
        print(r)
