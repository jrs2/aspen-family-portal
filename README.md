# Aspen family portal

A Claude skill (plus plain Python scripts) that pulls your children's courses, teachers,
grades by term and Georgia Milestones / MAP test scores from a Follett Aspen parent portal
(`<district>.myfollett.com`), saves them to Excel and builds an easy-to-read family report.

It uses **your own parent-portal login**. Nothing personal is stored in this repository:
your login goes in a local `config.json` that git ignores, and the pulled spreadsheets and
reports are ignored too.

## Use it with Claude

Add `skills/aspen-family-portal` as a skill, then ask Claude something like
"check my kids' Aspen grades". Claude asks for your district, username and password the
first time.

In Claude Code cloud sessions, the environment must be allowed to reach your district's
host (for example `ga-yourdistrict.myfollett.com`). Claude will ask you to approve that.

## Use it on your own

```bash
pip install requests beautifulsoup4 pandas openpyxl
cd skills/aspen-family-portal/scripts
cp config.example.json config.json      # then fill in district, username, password
python aspen_courses.py --discover      # check the account sees your students
python aspen_courses.py --grades-detail --out family.xlsx
python build_report.py family.xlsx --title "Our family"   # -> family_report.html
```

The district code is the part before `.myfollett.com`. You can also set
`ASPEN_DISTRICT`, `ASPEN_USER` and `ASPEN_PASS` as environment variables in place of
`config.json`.

## Notes

- Built and tested against a Georgia district. Other districts' Aspen sites may lay out
  assessments differently; course and grade pulls are the most portable part.
- This is not affiliated with Follett. Use it only with your own account.
