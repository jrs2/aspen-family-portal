#!/usr/bin/env python3
"""
build_report.py
===============
Turn the spreadsheet written by aspen_courses.py into an easy-to-read family
report page (one self-contained HTML file).

    python aspen_courses.py --grades-detail --out family.xlsx
    python build_report.py family.xlsx                # -> family_report.html
    python build_report.py family.xlsx --title "Our family" --out report.html

What it shows:
  * a headline and each student's average for the latest graded term
  * "What to know": automatic notes (big drops, grades below a B, low MAP scores)
  * one table per student: previous term, latest term and the change, lowest first
  * test scores in plain words (Milestones level, MAP percentile)

Nothing personal is written into this file: every name and grade comes from the
spreadsheet you pass in.
"""
import argparse
import datetime as dt
import html
import os
import re
import sys

import pandas as pd

E = html.escape
LEVELS = {4: "Distinguished", 3: "Proficient", 2: "Developing", 1: "Beginning"}
DROP_FLAG = 5      # points lost since last term worth mentioning
LOW_GRADE = 80     # below a B
LOW_MAP = 50       # MAP percentile worth mentioning


def first_name(full):
    return full.split(",", 1)[1].strip() if "," in full else full


def short_course(name):
    name = re.sub(r"\s+Grade\s+\d+\b", "", str(name))
    name = re.sub(r"\s+(MS|HS)$", "", name)
    return name.replace("Concepts & Connections", "").strip()


def tone(p):
    return "a" if p >= 90 else "b" if p >= 80 else "c" if p >= 70 else "f"


def term_order(terms):
    """Q1 < Q2 < S1 ... ; anything unknown keeps its first-seen order."""
    def key(t):
        m = re.match(r"([A-Za-z]+)(\d+)", str(t))
        return (m.group(1), int(m.group(2))) if m else (str(t), 0)
    return sorted(terms, key=key)


def load(path):
    sheets = pd.read_excel(path, sheet_name=None)
    courses = sheets.get("All courses")
    if courses is None:
        sys.exit("No 'All courses' sheet found. Run aspen_courses.py first.")
    tests = sheets.get("Assessments", pd.DataFrame())
    courses["percentage"] = pd.to_numeric(courses["percentage"], errors="coerce")
    return courses, tests


def student_block(full, s, tests):
    name = first_name(full)
    graded = s.dropna(subset=["percentage"])
    terms = term_order(graded["term"].dropna().unique())
    if not terms:
        return None
    cur = terms[-1]
    prev = terms[-2] if len(terms) > 1 else None
    now = graded[graded.term == cur].set_index("course")
    before = graded[graded.term == prev].set_index("course") if prev else None

    rows, notes = [], []
    for course, r in now.sort_values("percentage").iterrows():
        p = r.percentage
        pv = before.percentage.get(course) if before is not None else None
        if pv is not None and not pd.isna(pv):
            d = p - pv
            cls = "up" if d >= 1 else "down" if d <= -1 else "flat"
            ch = f"▲ {d:.0f}" if cls == "up" else f"▼ {-d:.0f}" if cls == "down" else "same"
            pv_txt = f"{pv:.0f}"
            if d <= -DROP_FLAG:
                notes.append(f"{E(short_course(course))} fell from {pv:.0f} to <b>{p:.0f}</b>")
        else:
            cls, ch, pv_txt = "flat", "", "&ndash;"
        if p < LOW_GRADE:
            notes.append(f"{E(short_course(course))} is at <b>{p:.0f}</b>")
        letter = "" if pd.isna(r.get("letter_grade")) else E(str(r.letter_grade)) + " "
        rows.append(
            f'<tr><td><b>{E(short_course(course))}</b><br><small>{E(str(r.teacher))}</small></td>'
            f'<td class="n">{pv_txt}</td><td class="n"><span class="g {tone(p)}">{letter}{p:.0f}</span></td>'
            f'<td class="n {cls}">{ch}</td></tr>')

    no_grade = [short_course(c) for c in s.drop_duplicates("course").course if c not in now.index]
    avg = now.percentage.mean()
    avg_prev = before.percentage.mean() if before is not None and len(before) else None

    test_rows = []
    t = tests[tests.student == full] if len(tests) else tests
    for _, r in t.iterrows():
        when = E(str(r.get("window", "")).title())
        if str(r.assessment).startswith("Georgia") and not pd.isna(r.get("achievement_level")):
            L = int(r.achievement_level)
            test_rows.append(
                f'<tr><td>State test (Milestones) &middot; {E(str(r.subject))}<br><small>{when}</small></td>'
                f'<td><span class="g {"a" if L == 4 else "b" if L == 3 else "c"}">Level {L} &middot; {LEVELS.get(L, "")}</span></td></tr>')
        elif str(r.assessment) == "MAP" and not pd.isna(r.get("percentile")):
            p = int(float(r.percentile))
            if p < LOW_MAP:
                notes.append(f"MAP {E(str(r.subject))} was better than only {p}% of students")
            test_rows.append(
                f'<tr><td>MAP &middot; {E(str(r.subject))}<br><small>{when}</small></td>'
                f'<td><span class="g {"a" if p >= 80 else "b" if p >= 60 else "c"}">Better than {p}% of students</span></td></tr>')

    change = "" if avg_prev is None else f" &middot; {avg - avg_prev:+.1f} from {E(prev)}"
    dcls = "flat" if avg_prev is None or abs(avg - avg_prev) < 0.5 else "up" if avg > avg_prev else "down"
    grade = s["grade"].dropna().iloc[0] if "grade" in s and s["grade"].notna().any() else ""
    school = s["school"].dropna().iloc[0] if "school" in s and s["school"].notna().any() else ""
    anchor = re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "student"

    tile = (f'<a class="tile" href="#{anchor}"><span>{E(name)}{" &middot; grade " + E(str(grade)) if grade != "" else ""}</span>'
            f'<strong>{avg:.0f}%</strong><span class="{dcls}">{E(cur)} average{change}</span></a>')
    if notes:
        know = f"<li><b>{E(name)}</b>: {avg:.1f}% average in {E(cur)}. " + "; ".join(notes) + ".</li>"
    else:
        know = f"<li><b>{E(name)}</b>: {avg:.1f}% average in {E(cur)}, nothing below a B and no big drops.</li>"
    section = (
        f'<section id="{anchor}"><h2>{E(name)} <small>{"Grade " + E(str(grade)) + " &middot; " if grade != "" else ""}{E(str(school))}</small></h2>'
        f'<h3>Report card</h3><table><thead><tr><th>Class</th><th class="n">{E(prev or "")}</th>'
        f'<th class="n">{E(cur)}</th><th class="n">Change</th></tr></thead><tbody>{"".join(rows)}</tbody></table>'
        f'<p class="note">Lowest grades listed first.{(" No grade given for: " + E(", ".join(no_grade)) + ".") if no_grade else ""}</p>'
        + (f'<h3>Test scores</h3><table class="t"><tbody>{"".join(test_rows)}</tbody></table>' if test_rows else "")
        + "</section>")
    return dict(name=name, anchor=anchor, tile=tile, know=know, section=section,
                low=now.percentage.min(), term=cur, flagged=bool(notes))


def build(path, out, title):
    courses, tests = load(path)
    blocks = [b for b in (student_block(full, s, tests) for full, s in courses.groupby("student", sort=False)) if b]
    if not blocks:
        sys.exit("No graded terms found yet - nothing to report.")
    term = blocks[0]["term"]
    low = min(b["low"] for b in blocks)
    headline = (f"Everyone is at a B or better for {term}" if low >= LOW_GRADE
                else f"Some {term} grades are below a B")
    today = dt.date.today().strftime("%B %-d, %Y")
    body = f"""<header><div class="wrap"><p class="kicker">{E(title)} &middot; pulled {today}</p>
<h1>{E(headline)}</h1><div class="tiles">{''.join(b['tile'] for b in blocks)}</div></div></header>
<main class="wrap"><section class="know"><h2>What to know</h2><ul>
{''.join(b['know'] for b in sorted(blocks, key=lambda b: not b['flagged']))}</ul></section>
<nav class="jump">Jump to: {' '.join(f'<a href="#{b["anchor"]}">{E(b["name"])}</a>' for b in blocks)}</nav>
{''.join(b['section'] for b in blocks)}
<p class="foot">Pulled from the Aspen parent portal. Milestones levels: 1 Beginning, 2 Developing, 3 Proficient,
4 Distinguished. MAP shows a percentile: the share of students nationally who scored lower.</p></main>"""
    page = f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{E(title)} — Aspen report</title>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Libre+Franklin:wght@400;600;800&display=swap">
<style>{CSS}</style></head><body>{body}</body></html>"""
    with open(out, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"Wrote report -> {out}")


CSS = r""":root{color-scheme:light dark;--bg:light-dark(#fffaf7,#1c1512);--band:light-dark(#ffe3dc,#2a1d18);--ink:light-dark(#1a1817,#f3ebe7);--soft:light-dark(#5e5450,#b9aca6);--line:light-dark(#ead6cf,#3a2c26);--teal:light-dark(#0d7680,#5ec4cc);--claret:light-dark(#990f3d,#f08aa9);--amber:light-dark(#9a5b00,#f0b45e);--ga:light-dark(#d8efe9,#143337);--gb:light-dark(#e9eef6,#232a36);--gc:light-dark(#fbe9d2,#3b2c17)}
:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:17px/1.55 "Libre Franklin",system-ui,sans-serif;overflow-x:clip}
html{scroll-padding-top:16px;scroll-behavior:smooth}
@media(prefers-reduced-motion:reduce){html{scroll-behavior:auto}}
.wrap{max-width:860px;margin:0 auto;padding:0 18px}
header{background:var(--band);padding:36px 0 30px}
.kicker{margin:0 0 6px;color:var(--soft);font-size:14px}
h1{font-weight:800;font-size:clamp(32px,6vw,48px);line-height:1.05;margin:0 0 24px}
.tiles{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}
@media(max-width:640px){.tiles{grid-template-columns:1fr}}
.tile{display:flex;flex-direction:column;gap:2px;background:var(--bg);border-radius:10px;padding:14px 16px;color:inherit;text-decoration:none;min-height:44px}
.tile:focus-visible,a:focus-visible{outline:3px solid var(--teal);outline-offset:2px}
.tile strong{font-size:40px;font-weight:800;line-height:1.1}
.tile span{font-size:14px;color:var(--soft)}
.up{color:var(--teal)!important}.down{color:var(--claret)!important}.flat{color:var(--soft)}
h2{font-weight:800;font-size:28px;line-height:1.15;margin:40px 0 12px}
h2 small{display:block;font-size:15px;font-weight:400;color:var(--soft);margin-top:4px}
h3{font-size:17px;margin:22px 0 6px}
.know ul{padding-left:20px;margin:0}.know li{margin:0 0 10px;max-width:68ch}
.jump{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:28px 0 0;color:var(--soft);font-size:15px}
.jump a{color:var(--teal);font-weight:600;padding:10px 14px;border:1px solid var(--line);border-radius:999px;text-decoration:none}
section+section{border-top:2px solid var(--ink);margin-top:36px}
table{width:100%;border-collapse:collapse}
th{font-size:14px;color:var(--soft);font-weight:600;text-align:left;padding:6px 8px;border-bottom:2px solid var(--ink)}
td{padding:10px 8px;border-bottom:1px solid var(--line);vertical-align:top}
td small{color:var(--soft);font-size:14px}
.n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
td.n{font-weight:600}
.g{display:inline-block;padding:2px 10px;border-radius:999px;font-weight:600;white-space:nowrap}
.g.a{background:var(--ga);color:var(--teal)}.g.b{background:var(--gb)}.g.c{background:var(--gc);color:var(--amber)}.g.f{background:var(--claret);color:#fff}
.t td:last-child{text-align:right}
.note{color:var(--soft);font-size:14px;margin:6px 0 0}
.foot{color:var(--soft);font-size:14px;margin:48px 0 40px;border-top:1px solid var(--line);padding-top:12px}
@media(max-width:600px){td,th{padding-inline:4px}.g{padding:2px 7px}}"""

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("xlsx", help="Spreadsheet from aspen_courses.py (best with --grades-detail).")
    ap.add_argument("--out", help="Output .html path (default: <xlsx name>_report.html).")
    ap.add_argument("--title", default="Family", help="Shown at the top of the page.")
    a = ap.parse_args()
    build(a.xlsx, a.out or os.path.splitext(a.xlsx)[0] + "_report.html", a.title)
