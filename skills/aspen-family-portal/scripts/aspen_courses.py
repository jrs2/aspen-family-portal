#!/usr/bin/env python3
"""
aspen_courses.py
================
Pull your students' courses, teachers, grades, and assessment scores
(Georgia Milestones EOG / MAP) from a Follett-hosted Aspen SIS
(*.myfollett.com) using your own parent-portal credentials, then export to Excel.

Modern Aspen districts (AspenGo / GO_MOBILE) serve an Angular login SPA and a
JSON REST API under /app/rest for schedule/grades. Assessment history still
lives in classic Aspen HTML pages; this script SSO-bridges into those too.

--------------------------------------------------------------------------------
QUICK START
--------------------------------------------------------------------------------
1. pip install requests beautifulsoup4 pandas openpyxl

2. Copy config.example.json to config.json:
       {
         "district": "ga-yourdistrict",
         "username": "your.parent.login",
         "password": "your-password",
         "students": [],
         "year": "current"
       }

3. python aspen_courses.py
   python aspen_courses.py --discover
   python aspen_courses.py --year previous
   python aspen_courses.py --grades-detail
   python aspen_courses.py --assessments-only
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime
from urllib.parse import quote, urlencode

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    sys.exit("Missing deps. Run: pip install requests beautifulsoup4 pandas openpyxl")


# Georgia Milestones EOG subject columns on the classic Aspen detail page.
_EOG_SUBJECTS = (
    ("ELA",
     "English/Language Arts Scale Score",
     "English/Language Arts Achievement Level",
     "ELA National Percentile Rank",
     "Lexile Score"),
    ("Math",
     "Math Scale Score",
     "Math Achievement Level",
     "Math National Percentile Rank",
     None),
    ("Science",
     "Science Scale Score",
     "Science Achievement Level",
     "Science National Percentile Rank",
     None),
    ("Social Studies",
     "Social Studies Scale Score",
     "Social Studies Achievement Level",
     "Social Studies National Percentile Rank",
     None),
)


def load_config():
    cfg = {
        "district": "",
        "username": "",
        "password": "",
        "students": [],
        "year": "current",
    }
    here = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(here, "config.json")
    if os.path.exists(path):
        with open(path) as f:
            cfg.update(json.load(f))
    cfg["district"] = os.environ.get("ASPEN_DISTRICT", cfg["district"])
    cfg["username"] = os.environ.get("ASPEN_USER", cfg["username"])
    cfg["password"] = os.environ.get("ASPEN_PASS", cfg["password"])
    if not cfg["district"] or not cfg["username"] or not cfg["password"]:
        sys.exit("Missing district/username/password. Fill config.json or set env vars.")
    return cfg


class Aspen:
    UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
          "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

    def __init__(self, district, username, password):
        self.district = district
        self.username = username
        self.password = password
        self.domain = f"https://{district}.myfollett.com"
        self.s = requests.Session()
        self.s.headers.update({
            "User-Agent": self.UA,
            "accept": "application/json",
            "deploymentId": district,
        })
        self._classic_ready = False

    def login(self):
        """AspenGo: POST form-urlencoded credentials to /app/rest/auth."""
        self.s.get(
            f"{self.domain}/aspen-login/?deploymentId={self.district}",
            timeout=20,
        )
        # Angular encodes the password with encodeURIComponent before putting
        # it in HttpParams (which encodes again) — match that double-encode.
        body = urlencode({
            "username": self.username,
            "password": quote(self.password, safe=""),
        })
        r = self.s.post(
            f"{self.domain}/app/rest/auth",
            data=body,
            headers={
                "Content-type": "application/x-www-form-urlencoded",
                "accept": "application/json",
                "deploymentId": self.district,
            },
            timeout=20,
        )
        if r.status_code != 200:
            sys.exit(f"Login failed (HTTP {r.status_code}). "
                     "Double-check district, username and password.")
        try:
            payload = r.json()
        except ValueError:
            sys.exit("Login failed: unexpected non-JSON response.")
        if payload.get("passwordExpired"):
            sys.exit("Login ok but password is expired — reset it in the portal first.")
        # Confirm session with a protected endpoint.
        check = self.s.get(f"{self.domain}/app/rest/students", timeout=20)
        if check.status_code != 200:
            sys.exit("Login failed. Double-check district, username and password.")
        return True

    def classic_sso(self):
        """Bridge the AspenGo session into classic Aspen HTML pages."""
        if self._classic_ready:
            return
        r = self.s.get(
            f"{self.domain}/app/rest/aspen/sso",
            params={"deploymentId": self.district},
            headers={
                "accept": "application/json",
                "deploymentId": self.district,
            },
            timeout=30,
            allow_redirects=True,
        )
        if r.status_code != 200 or "aspen/" not in r.url:
            sys.exit("Could not open classic Aspen session for assessments.")
        self._classic_ready = True

    def _classic_get(self, path):
        url = path if path.startswith("http") else f"{self.domain}/aspen/{path.lstrip('/')}"
        r = self.s.get(url, timeout=30, allow_redirects=True)
        r.raise_for_status()
        return r

    def _classic_form_post(self, soup, overrides):
        form = soup.find("form")
        if not form:
            raise RuntimeError("Classic Aspen form not found.")
        data = []
        seen = set()
        for inp in form.find_all("input"):
            name = inp.get("name")
            if not name:
                continue
            if name in overrides:
                if name not in seen:
                    data.append((name, overrides[name]))
                    seen.add(name)
            else:
                data.append((name, inp.get("value") or ""))
        for key, value in overrides.items():
            if key not in seen:
                data.append((key, value))
        action = form.get("action") or ""
        if not action.startswith("http"):
            action = (
                f"{self.domain}{action}" if action.startswith("/")
                else f"{self.domain}/aspen/{action}"
            )
        r = self.s.post(action, data=data, timeout=30, allow_redirects=True)
        r.raise_for_status()
        return r

    def _select_student(self, student_oid):
        r = self._classic_get("studentContextList.do?navkey=family.std.list")
        self._classic_form_post(
            BeautifulSoup(r.text, "html.parser"),
            {"userEvent": "2100", "userParam": student_oid},
        )

    def _assessment_list_records(self):
        """Parse Family > Assessments list rows: date, name, oid."""
        r = self._classic_get("assessmentList.do?navkey=family.std.list.asm")
        soup = BeautifulSoup(r.text, "html.parser")
        data_table = None
        for table in soup.find_all("table"):
            first = table.find("tr")
            if not first:
                continue
            headers = [c.get_text(" ", strip=True) for c in first.find_all(["th", "td"])]
            if "Date" in headers and "RawScore" in headers:
                data_table = table
                break
        if data_table is None:
            return []

        records = []
        for tr in data_table.find_all("tr")[1:]:
            texts = [c.get_text(" ", strip=True) for c in tr.find_all("td")]
            oid_match = re.search(r"ASM[0-9A-Za-z]+", tr.decode())
            if not oid_match:
                continue
            date = next((t for t in texts if re.match(r"\d{1,2}/\d{1,2}/\d{4}$", t)), "")
            name = next(
                (t for t in texts
                 if re.search(r"MAP|Milestone|EOG|CogAT|NNAT", t, re.I)),
                "",
            )
            if not name:
                continue
            try:
                sort_date = datetime.strptime(date, "%m/%d/%Y")
            except ValueError:
                sort_date = datetime.min
            records.append({
                "oid": oid_match.group(0),
                "date": date,
                "sort_date": sort_date,
                "name": name,
            })
        records.sort(key=lambda r: r["sort_date"], reverse=True)
        return records

    def _assessment_detail(self, assessment_oid):
        r = self._classic_get("assessmentList.do?navkey=family.std.list.asm")
        r = self._classic_form_post(
            BeautifulSoup(r.text, "html.parser"),
            {"userEvent": "2100", "userParam": assessment_oid},
        )
        if "assessmentDetail" not in r.url:
            r = self._classic_get(
                "assessmentDetail.do?navkey=family.std.list.asm.detail")
        soup = BeautifulSoup(r.text, "html.parser")
        fields = {}
        for prop in soup.select("td.detailProperty"):
            label = prop.get_text(" ", strip=True).rstrip(":")
            value_td = prop.find_next_sibling("td")
            fields[label] = value_td.get_text(" ", strip=True) if value_td else ""
        return fields

    @staticmethod
    def _map_subject(subject_name):
        text = subject_name or ""
        for key in ("Reading", "Math", "Science", "Language"):
            if re.search(rf"\b{key}\b", text, re.I):
                return key
        return text or "MAP"

    def get_latest_assessments(self, student_oid):
        """Latest Georgia Milestones EOG + latest MAP score per subject."""
        self.classic_sso()
        self._select_student(student_oid)
        records = self._assessment_list_records()
        if not records:
            return []

        rows = []

        eog = next(
            (r for r in records
             if re.search(r"Milestone|EOG", r["name"], re.I)),
            None,
        )
        if eog:
            fields = self._assessment_detail(eog["oid"])
            for subject, scale_key, level_key, pct_key, lexile_key in _EOG_SUBJECTS:
                scale = (fields.get(scale_key) or "").strip()
                level = (fields.get(level_key) or "").strip()
                pct = (fields.get(pct_key) or "").strip()
                lexile = (fields.get(lexile_key) or "").strip() if lexile_key else ""
                if not (scale or level or pct or lexile):
                    continue
                rows.append({
                    "assessment": "Georgia Milestones EOG",
                    "subject": subject,
                    "date": fields.get("Date") or eog["date"],
                    "window": fields.get("Administration Window") or "",
                    "grade_level": fields.get("Grade Level") or "",
                    "scale_score": scale,
                    "achievement_level": level,
                    "percentile": pct,
                    "rit": "",
                    "lexile": lexile,
                    "eog_projected": "",
                    "subject_detail": "",
                    "assessment_id": eog["oid"],
                })

        # Latest MAP administration window only — one row per subject.
        latest_map_by_subject = {}
        latest_window = None
        for rec in records:
            if rec["name"] != "MAP":
                continue
            fields = self._assessment_detail(rec["oid"])
            window = fields.get("Administration Window") or rec["date"]
            if latest_window is None:
                latest_window = window
            elif window != latest_window:
                break
            subject = self._map_subject(fields.get("Subject Name") or "")
            if subject in latest_map_by_subject:
                continue
            latest_map_by_subject[subject] = (rec, fields)

        for subject, (rec, fields) in sorted(latest_map_by_subject.items()):
            rows.append({
                "assessment": "MAP",
                "subject": subject,
                "date": fields.get("Date") or rec["date"],
                "window": fields.get("Administration Window") or "",
                "grade_level": fields.get("Grade Level") or "",
                "scale_score": "",
                "achievement_level": "",
                "percentile": fields.get("Percentile Rank") or "",
                "rit": fields.get("Overall RIT") or "",
                "lexile": fields.get("Lexile") or "",
                "eog_projected": fields.get("EOG Projected Proficiency") or "",
                "subject_detail": fields.get("Subject Name") or "",
                "assessment_id": rec["oid"],
            })

        return rows

    def _get(self, path, **params):
        r = self.s.get(f"{self.domain}/app/rest/{path}", params=params, timeout=20)
        r.raise_for_status()
        return r.json()

    def get_students(self):
        """Return list of {oid, name, schoolOid} for children on this account."""
        data = self._get("students")
        return [
            {
                "oid": st["studentOid"],
                "name": st.get("name") or st["studentOid"],
                "schoolOid": st.get("schoolOid"),
            }
            for st in data
        ]

    def get_schools(self, student_oid, year="current"):
        return self._get(
            "schools/forStudent",
            studentOid=student_oid,
            districtContext=year,
        )

    def get_demographics(self, student_oid):
        try:
            return self._get(f"students/demographics/{student_oid}")
        except requests.HTTPError:
            return {}

    def _section_lookup(self, student_oid):
        """Map masterScheduleOid -> section name / room from /courses."""
        try:
            courses = self._get("courses", student=student_oid)
        except requests.HTTPError:
            return {}
        lookup = {}
        for course in courses or []:
            for sec in course.get("simpleSections") or []:
                oid = sec.get("oid")
                if oid:
                    lookup[oid] = {
                        "section": sec.get("name") or "",
                        "room": sec.get("room") or "",
                    }
        return lookup

    def get_grade_terms(self, student_oid, school_oid, year="current"):
        """Posted grade terms (Q1, Q2, …) for a student/school/year."""
        try:
            return self._get(
                f"gradeTerm/{student_oid}",
                schoolYearContext=year,
                schoolOid=school_oid,
            ) or []
        except requests.HTTPError:
            return []

    def _classes_for_term(self, student_oid, school_oid, year, term_oid):
        return self._get(
            f"classes/{term_oid}",
            studentOid=student_oid,
            districtContext=year,
            schoolOid=school_oid,
        ) or []

    def _grade_lookup(self, classes):
        """Map studentScheduleOid -> {letter_grade, percentage}."""
        lookup = {}
        for c in classes or []:
            oid = c.get("studentScheduleOid")
            if not oid:
                continue
            lookup[oid] = {
                "letter_grade": c.get("sectionTermAverage") or "",
                "percentage": c.get("percentageValue") or "",
            }
        return lookup

    def get_courses(self, student_oid, year="current", school_oid=None,
                    grades_detail=False):
        """Schedule info for a student, with current or per-term grades."""
        schools = self.get_schools(student_oid, year=year)
        if not schools and not school_oid:
            return []
        school = schools[0] if schools else {"oid": school_oid, "name": ""}
        school_oid = school.get("oid") or school_oid
        school_name = school.get("name") or ""

        classes = self._classes_for_term(student_oid, school_oid, year, "all")
        if not classes:
            return []

        demo = self.get_demographics(student_oid)
        sections = self._section_lookup(student_oid)

        def base_row(c, term="", letter="", pct=""):
            mst = c.get("masterScheduleOid") or ""
            sec = sections.get(mst, {})
            return {
                "year": year,
                "school": school_name,
                "grade": demo.get("gradeLvl") or "",
                "yog": demo.get("yog") or "",
                "homeroom": demo.get("homeRoom") or "",
                "course": c.get("courseName") or "",
                "code": c.get("courseNumber") or "",
                "section": sec.get("section") or "",
                "room": sec.get("room") or "",
                "teacher": c.get("teacherName") or "",
                "teacher_email": c.get("teacherEmail") or "",
                "meeting_time": c.get("meetingTime") or "",
                "start_date": _ms_to_date(c.get("startDate")),
                "end_date": _ms_to_date(c.get("endDate")),
                "term": term,
                "letter_grade": letter,
                "percentage": pct,
                "course_id": c.get("studentScheduleOid") or "",
            }

        if grades_detail:
            terms = self.get_grade_terms(student_oid, school_oid, year=year)
            if not terms:
                # No posted terms yet — still return schedule with empty grades.
                return [base_row(c) for c in classes]
            courses = []
            for term in terms:
                term_id = term.get("gradeTermId") or ""
                term_oid = term.get("oid")
                if not term_oid:
                    continue
                graded = self._classes_for_term(
                    student_oid, school_oid, year, term_oid)
                by_oid = {c.get("studentScheduleOid"): c for c in graded}
                for c in classes:
                    g = by_oid.get(c.get("studentScheduleOid"), c)
                    courses.append(base_row(
                        c,
                        term=term_id,
                        letter=g.get("sectionTermAverage") or "",
                        pct=g.get("percentageValue") or "",
                    ))
            return courses

        # Default: one row per course with the portal's "current" term grade.
        current_grades = self._grade_lookup(
            self._classes_for_term(student_oid, school_oid, year, "current"))
        courses = []
        for c in classes:
            g = current_grades.get(c.get("studentScheduleOid"), {})
            courses.append(base_row(
                c,
                term="current",
                letter=g.get("letter_grade") or "",
                pct=g.get("percentage") or "",
            ))
        return courses


def _ms_to_date(value):
    if value in (None, ""):
        return ""
    try:
        return datetime.utcfromtimestamp(int(value) / 1000).strftime("%Y-%m-%d")
    except (TypeError, ValueError, OSError):
        return str(value)


def export_xlsx(course_rows, outfile, assessment_rows=None):
    import pandas as pd
    with pd.ExcelWriter(outfile, engine="openpyxl") as xl:
        if course_rows:
            df = pd.DataFrame(course_rows)
            cols = [
                "student", "year", "school", "grade", "yog", "homeroom",
                "course", "code", "section", "room", "teacher", "teacher_email",
                "meeting_time", "start_date", "end_date",
                "term", "letter_grade", "percentage", "course_id",
            ]
            df = df[[c for c in cols if c in df.columns]]
            df.to_excel(xl, sheet_name="All courses", index=False)
            for student in df["student"].unique():
                safe = str(student)[:31] or "Student"
                df[df["student"] == student].to_excel(
                    xl, sheet_name=safe, index=False)

        if assessment_rows:
            adf = pd.DataFrame(assessment_rows)
            acols = [
                "student", "assessment", "subject", "date", "window",
                "grade_level", "scale_score", "achievement_level",
                "percentile", "rit", "lexile", "eog_projected",
                "subject_detail", "assessment_id",
            ]
            adf = adf[[c for c in acols if c in adf.columns]]
            adf.to_excel(xl, sheet_name="Assessments", index=False)

    parts = []
    if course_rows:
        parts.append(f"{len(course_rows)} course rows")
    if assessment_rows:
        parts.append(f"{len(assessment_rows)} assessment rows")
    print(f"\nWrote {' + '.join(parts)} -> {outfile}")


def build_dashboard(course_rows, assessment_rows, outfile):
    """Self-contained HTML dashboard (grades table + charts) - no server needed."""
    import html as _html

    def pct_to_float(v):
        try:
            return float(str(v).replace("%", ""))
        except (TypeError, ValueError):
            return None

    students = sorted({r.get("student", "") for r in (course_rows or [])} |
                       {r.get("student", "") for r in (assessment_rows or [])})

    sections = []
    for student in students:
        s_courses = [r for r in course_rows if r.get("student") == student]
        s_assess = [r for r in assessment_rows if r.get("student") == student]

        # Current-term grade bar chart data
        grade_points = [
            {"label": f'{c.get("course","")}', "value": pct_to_float(c.get("percentage"))}
            for c in s_courses
            if c.get("term") == "current" and pct_to_float(c.get("percentage")) is not None
        ]

        # Assessment score chart data (scale score or RIT, whichever present)
        assess_points = [
            {
                "label": f'{a.get("assessment","")}: {a.get("subject","")}',
                "value": pct_to_float(a.get("scale_score") or a.get("rit")),
            }
            for a in s_assess
            if pct_to_float(a.get("scale_score") or a.get("rit")) is not None
        ]

        rows_html = "".join(
            f"<tr><td>{_html.escape(str(c.get('course','')))}</td>"
            f"<td>{_html.escape(str(c.get('teacher','')))}</td>"
            f"<td>{_html.escape(str(c.get('letter_grade','')))}</td>"
            f"<td>{_html.escape(str(c.get('percentage','')))}</td></tr>"
            for c in s_courses if c.get("term") == "current"
        )

        sections.append(f"""
        <section class="student">
          <h2>{_html.escape(student)}</h2>
          <div class="charts">
            <div class="chart-box"><canvas id="grades-{_html.escape(student)}"></canvas></div>
            <div class="chart-box"><canvas id="assess-{_html.escape(student)}"></canvas></div>
          </div>
          <table>
            <thead><tr><th>Course</th><th>Teacher</th><th>Grade</th><th>%</th></tr></thead>
            <tbody>{rows_html}</tbody>
          </table>
          <script>
            new Chart(document.getElementById('grades-{_html.escape(student)}'), {{
              type: 'bar',
              data: {{
                labels: {json.dumps([g["label"] for g in grade_points])},
                datasets: [{{ label: 'Current grade %', data: {json.dumps([g["value"] for g in grade_points])},
                  backgroundColor: '#6b7fd7' }}]
              }},
              options: {{ plugins: {{ title: {{ display: true, text: 'Current grades' }} }}, scales: {{ y: {{ min: 0, max: 100 }} }} }}
            }});
            new Chart(document.getElementById('assess-{_html.escape(student)}'), {{
              type: 'bar',
              data: {{
                labels: {json.dumps([a["label"] for a in assess_points])},
                datasets: [{{ label: 'Score', data: {json.dumps([a["value"] for a in assess_points])},
                  backgroundColor: '#d78b6b' }}]
              }},
              options: {{ plugins: {{ title: {{ display: true, text: 'Latest assessment scores' }} }} }}
            }});
          </script>
        </section>
        """)

    html_doc = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Aspen family dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>
  body {{ font-family: -apple-system, Helvetica, Arial, sans-serif; margin: 2rem; color: #222; }}
  h1 {{ margin-bottom: 0.25rem; }}
  .generated {{ color: #777; margin-top: 0; }}
  .student {{ margin-bottom: 3rem; border-top: 1px solid #ddd; padding-top: 1.5rem; }}
  .charts {{ display: flex; gap: 2rem; flex-wrap: wrap; }}
  .chart-box {{ width: 420px; height: 300px; }}
  table {{ border-collapse: collapse; margin-top: 1rem; width: 100%; max-width: 700px; }}
  th, td {{ border: 1px solid #ddd; padding: 6px 10px; text-align: left; font-size: 14px; }}
  th {{ background: #f5f5f7; }}
</style></head>
<body>
  <h1>Aspen family dashboard</h1>
  <p class="generated">Generated {datetime.now():%Y-%m-%d %H:%M}</p>
  {"".join(sections)}
</body></html>"""

    with open(outfile, "w") as f:
        f.write(html_doc)
    print(f"Wrote dashboard -> {outfile}")


def main():
    ap = argparse.ArgumentParser(
        description="Pull Aspen courses, grades, and assessment scores for your kids.")
    ap.add_argument("--discover", action="store_true",
                    help="Just list detected students.")
    ap.add_argument("--year", choices=["current", "previous", "both"], default=None,
                    help="School year context (default: both).")
    ap.add_argument("--grades-detail", action="store_true",
                    help="One row per course per posted term (Q1/Q2/…). "
                         "Default is current-term grade only.")
    ap.add_argument("--assessments-only", action="store_true",
                    help="Skip courses/grades; only pull latest EOG/MAP scores.")
    ap.add_argument("--skip-assessments", action="store_true",
                    help="Skip assessment pull (courses/grades only).")
    ap.add_argument("--out", default=None, help="Output .xlsx path.")
    ap.add_argument("--no-dashboard", action="store_true",
                    help="Skip generating the HTML dashboard.")
    args = ap.parse_args()

    cfg = load_config()
    year = args.year or cfg.get("year") or "both"
    a = Aspen(cfg["district"], cfg["username"], cfg["password"])
    print(f"Logging in to {a.domain} as {cfg['username']} ...")
    a.login()
    print("Logged in.")

    configured = cfg.get("students") or []
    if configured:
        students = [{"oid": o, "name": o, "schoolOid": None} for o in configured]
    else:
        students = a.get_students()

    if args.discover:
        print(f"\nDetected {len(students)} student(s):")
        for st in students:
            print(f"  {st['oid']}  {st['name']}")
        return

    if not students:
        sys.exit("No students found on this account.")

    all_rows = []
    if not args.assessments_only:
        years = ["current", "previous"] if year == "both" else [year]
        mode = "all terms" if args.grades_detail else "current term grades"
        for st in students:
            for y in years:
                print(f"Pulling courses for {st['name']} ({y} year, {mode}) ...")
                courses = a.get_courses(
                    st["oid"], year=y, school_oid=st.get("schoolOid"),
                    grades_detail=args.grades_detail,
                )
                for c in courses:
                    c["student"] = st["name"]
                    all_rows.append(c)
                graded = sum(
                    1 for c in courses
                    if c.get("letter_grade") or c.get("percentage"))
                print(f"  {len(courses)} rows ({graded} with grades)")

    assessment_rows = []
    if not args.skip_assessments:
        for st in students:
            print(f"Pulling latest assessments for {st['name']} ...")
            scores = a.get_latest_assessments(st["oid"])
            for row in scores:
                row["student"] = st["name"]
                assessment_rows.append(row)
            print(f"  {len(scores)} score rows")

    if not all_rows and not assessment_rows:
        sys.exit("No courses or assessments found for any student.")

    here = os.path.dirname(os.path.abspath(__file__))
    outfile = args.out or os.path.join(
        here, f"aspen_courses_{datetime.now():%Y%m%d}.xlsx")
    export_xlsx(all_rows, outfile, assessment_rows=assessment_rows)

    if not args.no_dashboard:
        dash_file = os.path.splitext(outfile)[0] + "_dashboard.html"
        build_dashboard(all_rows, assessment_rows, dash_file)


if __name__ == "__main__":
    main()
