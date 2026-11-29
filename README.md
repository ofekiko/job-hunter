# Job Hunter 🔎

**Automated job search for CS students in Israel.** Every two hours it scans about 55 company career sites and job boards through their public APIs, scores each relevant posting from 1 to 10 against my CV, and emails me: an instant alert for strong matches, a daily digest, and a weekly reminder.

I built it because finding student positions meant checking dozens of sites by hand every day. It was developed with **Claude Code** (AI-assisted development): I defined the requirements, tested the output against real postings, and caught scoring bugs that were then fixed.

![Daily digest email](docs/email-preview.png)

---

## Features

- **~55 sources, one scan:** company career sites (Workday, Greenhouse, Ashby, Lever, Comeet), Amazon, Microsoft and Google job APIs, the Drushim job board, and a university career board.
- **Relevance filter:** keeps student, intern, junior and part-time technical roles in Israel, and drops senior, non-technical, and PhD-only roles.
- **Score from 1 to 10** for every posting, with a one-line explanation. It reads the full job description and checks the topic, skill overlap with my CV, required semesters left, years of experience, GPA requirements, location, and how competitive the company is.
- **CV tips 💡:** which project or course to highlight for each job, and which skills it mentions that are missing from my CV.
- **Emails:**
  - an instant alert for new jobs scoring 8+
  - a daily digest at 10:00 (also on quiet days, so I know it ran)
  - a weekly reminder of good jobs I haven't handled yet
  - a follow-up reminder 12 days after I mark a job as applied, with a ready LinkedIn message, plus a notice when a job I applied to is taken down
- **Application tracker:** a local web page for marking each job (applied, interview, rejected, not interested) with notes. Statuses feed back into the reminders, and job types I keep rejecting get lower scores.
- **Robust runs:** 30-second timeouts, retries on rate limits (HTTP 429) and server errors, a per-run log, and a scheduled task that wakes the PC from sleep.

## How it works

```
Windows Task Scheduler (every 2 hours)
        │
        ▼
job-hunter.ps1
  1. Fetch postings ── Workday / Greenhouse / Ashby / Lever / Comeet APIs
                    ── Amazon, Microsoft, Google job search
                    ── Drushim (data embedded in the page) · TopMatch
  2. Filter ─────────  student / junior / part-time, technical, in Israel
  3. Score 1-10 ─────  full job description vs. profile.json (skills, projects, GPA, semesters...)
  4. Compare ────────  seen.json (already sent?) · tracker.csv (my statuses)
  5. Email ──────────  Gmail SMTP: instant alert / daily digest / weekly reminder / follow-ups
  6. Save ───────────  tracker.csv · seen.json · state.json · runs.log

tracker.ps1 ── tiny local web server (localhost only) ── tracker.html (status per job)
```

## Tech

- **PowerShell 5.1** (built into Windows, so nothing to install)
- `System.Net.WebClient` with a custom timeout, plus JSON parsing of each platform's public API
- Gmail SMTP with an app password, encrypted on disk with Windows DPAPI (`Export-Clixml`)
- `HttpListener` for the local tracker page, Windows Task Scheduler for scheduling

## Setup (Windows)

1. Clone the repo and create your profile:
   ```powershell
   git clone https://github.com/ofekiko/job-hunter.git
   cd job-hunter
   copy profile.example.json profile.json
   ```
2. Edit `profile.json`: your skills, projects, GPA, semesters left, and preferences.
3. Create a Gmail **app password** (2-Step Verification must be on): https://myaccount.google.com/apppasswords
4. Run the setup. It saves the password encrypted, sends a first email, and schedules the scans:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\setup.ps1
   ```

Useful commands:
```powershell
.\job-hunter.ps1 -DryRun   # scan and write last-report.html without sending email
.\job-hunter.ps1 -All      # email all relevant open jobs now
.\tracker.ps1              # open the application tracker in the browser
```

## Configuration

| File | What it holds |
|---|---|
| `profile.json` | Your CV and preferences (git-ignored; start from `profile.example.json`) |
| `companies.json` | The list of sources: platform type and board ID per company |
| `schedule.ps1` | The scan schedule (every 2 hours, 08:00 to 22:00) |

Adding a company that uses Greenhouse, for example, is one line in `companies.json`:
```json
{ "name": "Some Company", "type": "greenhouse", "board": "somecompany" }
```

## Privacy

Everything personal stays on your machine and is excluded by `.gitignore`: the encrypted email password, `profile.json`, the tracker, the sent-jobs history, logs, and generated emails. The tracker server listens on `localhost` only.

## Notes

- The tool reads public job-board APIs and pages, with short delays between requests. It's meant for personal use.
- Job sites change their pages over time. When a source fails, the email lists it under "could not read", and the other sources still run.
- The emails and job topics are in Hebrew, since the target market is Israel.
