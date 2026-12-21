#!/usr/bin/env python3
"""
widget_data.py
==============
Turn the spreadsheet written by aspen_courses.py into the small data.json that the
"Family Grades" iPhone widget reads.

    python aspen_courses.py --grades-detail --no-dashboard --out family.xlsx
    python widget_data.py family.xlsx --out data.json

Shape (all values come from the spreadsheet; nothing is hard-coded):
{"at": "<UTC time>", "term": "Q2", "prev": "Q1",
 "kids": [{"name": "<first name>", "grade": 6, "avg": 94.1, "was": 94.6,
           "classes": [{"name": "<short course name>", "now": 88, "was": 87}, ...],
           "map": {"Math": 87, "Reading": 60}}]}
"""
import argparse
import datetime as dt
import json
import re
import sys

import pandas as pd

MAX_NAME = 20  # the widget's room for a class name


def short_course(name):
    n = str(name)
    n = re.sub(r"\s+Grade\s+\d+\b", "", n)
    n = re.sub(r"\s+(MS|HS)$", "", n)
    for a, b in [("Concepts & Connections", ""), ("Enhanced ", ""), ("Advanced Theatre Arts (Drama)", "Theatre (Drama)"),
                 ("Accelerated Mathematics", "Accelerated Math"), (" Advanced", ""), ("Composition", "Comp."),
                 (" AB", "")]:
        n = n.replace(a, b)
    n = re.sub(r"\s+", " ", n).strip()
    if len(n) > MAX_NAME:
        n = n.replace("Honors ", "Hon. ")
    return n if len(n) <= MAX_NAME else n[:MAX_NAME - 1].rstrip() + "."


def term_order(terms):
    def key(t):
        m = re.match(r"([A-Za-z]+)(\d+)", str(t))
        return (m.group(1), int(m.group(2))) if m else (str(t), 0)
    return sorted(terms, key=key)


def build(path):
    sheets = pd.read_excel(path, sheet_name=None)
    c = sheets.get("All courses")
    if c is None:
        sys.exit("No 'All courses' sheet found.")
    a = sheets.get("Assessments", pd.DataFrame())
    c["percentage"] = pd.to_numeric(c["percentage"], errors="coerce")
    graded = c.dropna(subset=["percentage"])
    terms = term_order(graded["term"].dropna().unique())
    out = {"at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
           "term": terms[-1] if terms else "", "prev": terms[-2] if len(terms) > 1 else "", "kids": []}
    if not terms:
        return out
    cur, prev = out["term"], out["prev"]
    for full, s in c.groupby("student", sort=False):
        g = s.dropna(subset=["percentage"])
        now = g[g.term == cur].drop_duplicates("course").set_index("course").percentage
        was = g[g.term == prev].drop_duplicates("course").set_index("course").percentage if prev else pd.Series(dtype=float)
        if now.empty:
            continue
        maps = {}
        if len(a):
            for _, r in a[(a.student == full) & (a.assessment == "MAP")].iterrows():
                if not pd.isna(r.get("percentile")):
                    maps[str(r.subject)] = int(float(r.percentile))
        out["kids"].append({
            "name": full.split(",", 1)[1].strip() if "," in full else full,
            "grade": int(s.grade.dropna().iloc[0]) if "grade" in s and s.grade.notna().any() else None,
            "avg": round(float(now.mean()), 1),
            "was": round(float(was.mean()), 1) if len(was) else None,
            "classes": [{"name": short_course(k), "now": round(float(v)), "was": round(float(was[k])) if k in was else None}
                        for k, v in now.items()],
            "map": maps,
        })
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("xlsx")
    ap.add_argument("--out", default="data.json")
    a = ap.parse_args()
    d = build(a.xlsx)
    s = json.dumps(d, separators=(",", ":"))
    if len(s) > 16000:
        sys.exit("data.json would be over 16 KB")
    open(a.out, "w").write(s)
    print(f"Wrote {a.out}: {len(d['kids'])} students, {len(s)} bytes")
