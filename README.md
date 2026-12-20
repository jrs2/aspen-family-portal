# Aspen family portal

A Claude skill (plus plain Python scripts) that pulls your children's courses, teachers,
grades by term and Georgia Milestones / MAP test scores from a Follett Aspen parent portal
(`<district>.myfollett.com`), saves them to Excel and builds an easy-to-read family report.

It uses **your own parent-portal login**. Nothing personal is stored in this repository:
your login goes in a local `config.json` that git ignores, and the pulled spreadsheets and
reports are ignored too.

## Add it to Claude

**Claude Code:** run this in Claude Code (one step on Claude Code 2.1.275 or later):

```
/plugin install aspen-family-portal --marketplace jrs2/aspen-family-portal
```

On older versions, run these two instead:

```
/plugin marketplace add jrs2/aspen-family-portal
/plugin install aspen-family-portal@aspen-family-portal
```

**Claude app or website:** download [`dist/aspen-family-portal-skill.zip`](dist/aspen-family-portal-skill.zip),
then in Claude go to **Settings → Capabilities → Skills → Upload skill** and choose the zip.
A regular claude.ai chat can't reach your school's Aspen site, so run it from Claude Code
or the Claude Desktop app.

Then ask Claude: **"Check my kids' Aspen grades."** The first time, it asks for your
district code (the part before `.myfollett.com` in your Aspen address, for example
`ga-yourdistrict`) and your Aspen parent username and password. Your login stays on your
own computer and is never uploaded.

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
