# Briticana Internship Pulse

This is an awareness survey for students in the UK, EU and US. Students:
1. sign up first: name, email, WhatsApp, country, university, optional college email and LinkedIn, and the internship field they want;
2. answer 10 tap-only questions (11 if the €149 price feels too high). Each question shows an insight about internships beside it: a bold quote on the right on laptops (above the question on phones), and a short explanation under the answers;
3. get a personal **internship profile**: a persona, a readiness score, their ideal internship, what would move them forward, and a live comparison with their university and country.

The site introduces ideas from Briticana's model (live company projects, graded portfolio, recruiter verification) only through the insight cards. It makes no offer and promises nothing beyond the on-screen profile. The results screen asks the student to share the survey.

## Files
- `index.html`: the whole site. Questions, insights, companies, university domains and settings are all in `CONFIG` / `QUESTIONS` at the top of the script.
- `apps-script/Code.gs`: the Google Sheets backend.
- `assets/`: logo, plus `companies/` and `universities/` folders for logo files.

## Google Sheet columns
There is one row per student. The row is created at sign-up with **Stage = Lead**, so you keep their details even if they stop halfway. It becomes **Completed** when they finish.

Columns: Name, Email, WhatsApp, Country, University, College email, LinkedIn, Internship field, the answers, **Profile**, **Readiness**, **Lead tier** (Hot / Warm / Cold, based on the €149 answer, the student offer, duration and interest; students never see it), invite code, and who referred them.

There are 10 questions, plus an 11th for some students. Q10 asks whether €149 a month is fair. If the student answers "Yes, that's fair", the survey ends there. Any other answer opens Q11, the student offer: €141 for one month (5% off) or €134 a month for 3+ months (10% off). Q11 stays blank in the sheet for students who said yes.

## Connecting Google Sheets (5 min)
1. Create a Google Sheet, then open **Extensions → Apps Script**.
2. Paste in `Code.gs` and save.
3. Click **Deploy → New deployment → Web app**. Set Execute as: **Me** and Who has access: **Anyone**. Deploy and authorise.
4. Copy the `/exec` URL into `CONFIG.SCRIPT_URL` in `index.html`.

Until a URL is set, the page runs in **demo mode** with sample numbers and shows a banner saying so.

## Logos
- **Companies:** put PNGs in `assets/companies/` and set `logo:` on each company in `CONFIG.COMPANIES`. Until then, each company shows as a grey wordmark.
- **University emblems:** the page loads each university's own site icon from its web domain (`CONFIG.UNI_DOMAINS`). When a student gives a college email, its domain is learned automatically. For the best quality, put real crest files in `assets/universities/` and map them in `CONFIG.UNI_LOGOS`. A university with no icon shows an initials badge.
- **Countries:** limited to the UK, US and the 27 EU countries. Flags load from flagcdn.com.

## Before launch
- Set `CONFIG.PRIVACY_URL` to your privacy notice.
- Check you're allowed to show the employer names and logos.

## Security
- **Never share the Google Sheet itself** ("Anyone with the link" on the sheet's Share button). The web app's "Who has access: Anyone" setting is different and safe: it only lets the page add entries and read totals.
- The sheet's address is not in the code. The script finds its own sheet, so nothing in this repo points to it.
- Nothing can read a student's row back out. The public stats return counts only.
- Answers are checked against the real options, and a university only shows publicly once 3 students have named it.
- Bots are filtered by a hidden trap field, a minimum time on the form, and a cap of 3 rows per email.
- The lead tier (Hot / Warm / Cold) is worked out in the script, so it isn't visible in the page.
- If you change an answer option in `index.html`, update `ALLOWED` in `Code.gs` too, or that answer won't be saved.
