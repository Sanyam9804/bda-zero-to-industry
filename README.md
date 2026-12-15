# BDA Zero-to-Industry Career Academy

A free, practical, beginner-friendly training and job-preparation system that takes you from zero to a confident, job-ready **Business Development Associate (BDA)**. Examples use Indian companies and business situations. All data is fictional.

## What you get
- 12 learning levels with lessons, exercises, scripts, role-plays and answer keys
- Excel workbooks (real `.xlsx` files with working formulas) and CRM practice datasets
- 10 cold-calling scenarios, 10 objection modules, email/WhatsApp/LinkedIn templates
- 6 industry projects, a 100+ question interview bank, mock interviews
- Daily practice plans, weekly tests and a 100-point assessment system

## Start here
1. Read [00-START-HERE/HOW_TO_USE.md](00-START-HERE/HOW_TO_USE.md)
2. Pick a schedule in [00-START-HERE/STUDY_SCHEDULES.md](00-START-HERE/STUDY_SCHEDULES.md)
3. Follow [ROADMAP.md](ROADMAP.md) in order
4. Log every day in [DAILY_PROGRESS.md](DAILY_PROGRESS.md)

## Repository map
| Folder | Purpose |
|---|---|
| 00-START-HERE | How to use, schedules, daily system, assessments |
| 01 … 12 | The 12 learning levels |
| 13-INDUSTRY-PROJECTS | 6 portfolio projects |
| 14-INTERVIEW-PREPARATION | HR, sales, scenario, Excel and company-specific prep |
| 15-PRACTICE-LAB | Role-play cards, daily drills, mock-test papers |
| 16-CHEAT-SHEETS | One-page revision sheets |
| 17-RESOURCES | Free tools, reading, glossary, regulations notes |

## Per-topic lessons
Each level has a `topics/` folder with one file per topic (192 in total) in the full 16-part format, plus grouped overview lessons, datasets and answer keys.

## Tracking files
[ROADMAP.md](ROADMAP.md) · [BUILD_PROGRESS.md](BUILD_PROGRESS.md) (what is built) · [DAILY_PROGRESS.md](DAILY_PROGRESS.md) (your log) · [PROJECT_TRACKER.md](PROJECT_TRACKER.md) · [INTERVIEW_TRACKER.md](INTERVIEW_TRACKER.md)

## Honest disclaimers
- This is training material, not a promise of a job or salary. Pay, targets and policies vary by company.
- Legal and regulatory notes (TRAI/DLT, DPDP Act, RBI/SEBI/RERA) are awareness-level. Always follow your employer's compliance guidance.
- Tool screens (HubSpot, Zoho, Salesforce) change often; learn the concepts and adapt.

## Regenerating the Excel files
Workbooks are produced by scripts in `17-RESOURCES/scripts/`. Run `python 17-RESOURCES/scripts/build_all.py` (needs `openpyxl`).
