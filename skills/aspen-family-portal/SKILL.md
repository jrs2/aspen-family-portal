---
name: aspen-family-portal
description: Pull a family's courses, teachers, current grades, and Georgia Milestones EOG / MAP assessment scores from a Follett Aspen SIS parent portal (*.myfollett.com), export to Excel, and build an inline dashboard with grade and score charts. Use this whenever the user asks to check their kids' Aspen grades, courses, report card, or test scores, or mentions "Aspen", "myfollett", or a school parent portal pull. Requires network access to the district's myfollett.com domain — this only works in environments with unrestricted outbound network (Claude Code, Claude Desktop, Cowork with local execution), not in claude.ai's hosted sandbox.
---

# Aspen Family Portal

Runs `scripts/aspen_courses.py`, which logs into a Follett Aspen parent portal with
the family's own credentials and pulls courses, current grades, and the latest
assessment scores (Georgia Milestones EOG, MAP) for each linked student.

## Before running

1. **Check network access.** This script needs to reach `https://<district>.myfollett.com`.
   - Claude Code on the web / cloud sessions: the environment's network allowlist must
     include the district's host (e.g. `ga-yourdistrict.myfollett.com`). If a request is
     refused by the proxy, propose adding that exact host to the environment's allowed
     hosts (the user approves it once), then continue.
   - claude.ai's hosted code execution can't reach it at all: tell the user this needs
     Claude Code, Claude Desktop, or another environment with normal network access.

2. **Get credentials, don't store them in the skill.** Never hardcode a real
   district/username/password into this skill folder or commit them anywhere the skill
   itself gets packaged/shared. Instead, each session:
   - Check if a `config.json` already exists next to the script (the user's own
     local, git-ignored copy). If so, use it.
   - If not, ask the user for district code, username, and password conversationally,
     write them to `scripts/config.json` (gitignored, local-only), and proceed.
   - The district code is the subdomain before `.myfollett.com` (e.g. `ga-yourdistrict`
     for `ga-yourdistrict.myfollett.com`).

3. Install deps if needed: `pip install requests beautifulsoup4 pandas openpyxl --break-system-packages`

4. **Never put the login anywhere else.** No passwords in reports, artifacts, commits,
   environment settings or widget code. If the user typed their password in chat,
   suggest they change it afterward.

## Running it

```bash
python scripts/aspen_courses.py                  # current-term grades + latest assessments, all students
python scripts/aspen_courses.py --discover        # just list detected students (good first run)
python scripts/aspen_courses.py --grades-detail    # one row per course per posted term (Q1/Q2/...)
python scripts/aspen_courses.py --assessments-only # skip courses, just pull EOG/MAP scores
python scripts/aspen_courses.py --year both        # current + previous year
```

Run with `--discover` first if the user hasn't set `students` in config.json, to confirm
the account and student list look right before pulling everything.

Output: an `.xlsx` (one sheet per student plus an "All courses" and "Assessments" sheet)
and an `_dashboard.html` file with per-student bar charts (current grades, latest
assessment scores) and a grade table — generated automatically unless `--no-dashboard`
is passed.

## Default run (recommended)

```bash
python scripts/aspen_courses.py --grades-detail --out family.xlsx   # every posted term + test scores
python scripts/build_report.py family.xlsx --title "<family name>"   # -> family_report.html
```

Use `--grades-detail` by default: early in a new term the current term often has no
grades yet, and a plain run then shows nothing useful. The detail run includes every
posted term (Q1, Q2, ...), so the report can show the latest graded term and the change
from the one before.

`build_report.py` writes an easy-to-read page: a headline, each student's average,
an automatic "What to know" list (drops of 5+ points, grades below a B, MAP below the
50th percentile), one table per student (previous term, latest term, change, lowest
first) and test scores in plain words. Prefer it over the older `_dashboard.html`.

## iPhone widget data

`python scripts/widget_data.py family.xlsx --out data.json` turns the same spreadsheet into
the small `data.json` that a "Family Grades" iPhone widget reads: each student's latest-term
average, last term's average, class grades for both terms and MAP percentiles.

## Presenting results

- Show the `build_report.py` page (publish it as a private artifact if that tool is
  available, or present the file). It contains the children's names and grades: keep it
  private and never share it on the user's behalf.

- If a file-presenting tool is available, present both the `.xlsx` and the
  `_dashboard.html` to the user.
- If you're in a chat context where you can render inline visuals (e.g. the
  Visualizer), read the exported course/assessment rows and additionally build 1-2
  inline charts (current grade by course, assessment scores by subject) rather than
  just linking the HTML file — that's usually more useful than a file the user has
  to open separately.
- Flag any students with missing or unusually low grades/scores in plain language,
  don't just dump the table.

## Troubleshooting

- **Login fails / HTTP error on `/app/rest/auth`**: double check district code,
  username, password. A `passwordExpired` response means they need to reset it in
  the portal first.
- **No assessments returned**: not every district posts EOG/MAP through the
  Assessments tab; some only show it via a separate portal. Say so rather than
  assuming the script is broken.
- **Connection/DNS errors**: almost always the network-restriction issue from step 1
  above, not a bug in the script.
