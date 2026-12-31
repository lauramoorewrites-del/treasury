#!/usr/bin/env python3
"""Record every date each Thought Binder entry was updated.

Rebuilds _data/update_history.json from the git history of each entry's `updated:` line (following renames),
plus its current value, so the record covers the whole life of the site and keeps itself current: sync.py runs
this on every rebuild. Format: {slug: {"title": ..., "created": "YYYY-MM-DD", "updates": ["YYYY-MM-DD", ...]}}
where "updates" lists each distinct date the entry's `updated:` field has held, oldest first (the creation
date counts when the entry was first published with it).

  python3 _tools/update_history.py          # rebuild the file
  python3 _tools/update_history.py --stats  # rebuild and print a short summary
"""
import datetime
import glob
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "_data", "update_history.json")
MONTHS = {m: i for i, m in enumerate(["January", "February", "March", "April", "May", "June", "July", "August",
                                      "September", "October", "November", "December"], 1)}


def iso(s):
    s = s.strip().strip('"').strip("'")
    m = re.fullmatch(r"(\d{1,2}) ([A-Z][a-z]+) (\d{4})", s)
    if not m or m.group(2) not in MONTHS:
        return None
    return datetime.date(int(m.group(3)), MONTHS[m.group(2)], int(m.group(1))).isoformat()


def field(text, key):
    m = re.search(rf"^{key}:\s*(.*)$", text, re.M)
    return m.group(1) if m else ""


def history(path):
    rel = os.path.relpath(path, ROOT)
    out = subprocess.run(["git", "log", "--follow", "-p", "--format=commit %H", "--", rel],
                         cwd=ROOT, capture_output=True, text=True).stdout
    dates = set()
    for line in out.splitlines():
        m = re.match(r'^\+updated:\s*(.*)$', line)
        if m:
            d = iso(m.group(1))
            if d:
                dates.add(d)
    return dates


def build():
    data = {}
    for path in sorted(glob.glob(os.path.join(ROOT, "_pages", "*.md"))):
        slug = os.path.basename(path)[:-3]
        text = open(path, encoding="utf-8").read()
        dates = history(path)
        cur = iso(field(text, "updated"))
        if cur:
            dates.add(cur)
            # a later date that was rolled back (a correction wrongly marked as an update) doesn't count
            dates = {d for d in dates if d <= cur}
        created = iso(field(text, "created"))
        if created:
            # dates before creation are leftovers from date corrections at first publication
            dates = {d for d in dates if d >= created}
        title = field(text, "title").strip().strip('"')
        data[slug] = {"title": title, "created": created, "updates": sorted(dates)}
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    new = json.dumps(data, ensure_ascii=False, indent=1) + "\n"
    old = open(OUT, encoding="utf-8").read() if os.path.exists(OUT) else ""
    if new != old:
        with open(OUT, "w", encoding="utf-8") as f:
            f.write(new)
    return data, new != old


def stats(data):
    total = sum(len(v["updates"]) for v in data.values())
    by_month = {}
    for v in data.values():
        for d in v["updates"]:
            by_month[d[:7]] = by_month.get(d[:7], 0) + 1
    print(f"{len(data)} entries, {total} recorded update dates")
    print("by month: " + ", ".join(f"{k}: {by_month[k]}" for k in sorted(by_month)))
    top = sorted(data.items(), key=lambda kv: -len(kv[1]["updates"]))[:8]
    print("most updated: " + "; ".join(f"{v['title']} ({len(v['updates'])})" for _, v in top))


if __name__ == "__main__":
    d, changed = build()
    if "--stats" in sys.argv:
        stats(d)
    else:
        print("update history " + ("rebuilt" if changed else "unchanged"))
