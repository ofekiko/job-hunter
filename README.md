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

  ![Application tracker (sample data)](docs/tracker-preview.png)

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

## Make it yours

Everything personal lives in two JSON files, so you can adapt the tool to your own CV without touching the code.

**1. Start from an example profile.** The [`examples/`](examples/) folder has ready-made profiles for backend, QA/automation, data/AI, and embedded/hardware students. Copy the closest one to `profile.json` and edit it.

**2. Fill in `profile.json`:**

| Field | What it does |
|---|---|
| `gpa`, `semestersLeft` | Compared with GPA and "semesters left" requirements in job descriptions |
| `skills` | Skills from your CV (regular expressions). More matches in a job = higher score |
| `missingSkills` | Skills that make a job a poor fit for you. Two or more matches lower the score |
| `learnSkills` | Skills worth learning. Mentioned in the CV tips when a job asks for them |
| `projects` | Your projects and their keywords. The tip says which project to highlight for each job |
| `topicTips`, `experienceTips` | What to mention for each job topic, or when the description matches a pattern |
| `followUpMessage` | The LinkedIn message in the follow-up reminder |
| `farLocations` | Locations that lower the score (unless the job also lists a city in central Israel) |
| `dislikes` | Title rules that change the score: a negative `penalty` lowers it, a positive one raises it |
| `veryCompetitive` | Companies that get one point less, so realistic options rank higher |
| `alertScore`, `digestHour`, `weeklyDay`, `reminderMinScore`, `followUpDays` | When and what to email |

**3. Adjust the sources in `companies.json`.** Add or remove companies freely. Adding a company that uses Greenhouse, for example, is one line:
```json
{ "name": "Some Company", "type": "greenhouse", "board": "somecompany" }
```
The board ID is the part of the company's careers URL after `boards.greenhouse.io/` (or after `jobs.ashbyhq.com/` for `"type": "ashby"`). The `topmatch` entry is Bar-Ilan University's career board; if you study elsewhere, remove it. The `drushim` entry holds the search keywords for the Drushim job board.

**4. Check the scores.** Run `.\job-hunter.ps1 -DryRun` and open `last-report.html`. Every job shows why it got its score, so you can see which rule to tune.

| Other files | What they hold |
|---|---|
| `schedule.ps1` | The scan schedule (every 2 hours, 08:00 to 22:00) |
| `tracker.ps1`, `tracker.html` | The local application tracker |

## Troubleshooting

**The daily digest didn't arrive at 10:00.** Start by opening `runs.log`: every scan writes a start line, a done line, and every email it sent.

- **No scan around 10:00 in the log:** the scheduled task didn't run. Common reasons:
  - **The computer was off.** Missed scans run as soon as it's turned on, and the digest goes out then.
  - **You were signed out of Windows.** The task runs only while you're signed in. A locked screen or sleep is fine, since the task wakes the computer, but a full sign-out isn't.
  - **Sleep without wake timers.** Make sure *Allow wake timers* is on in the power plan settings (Control Panel → Power Options → Change plan settings → Change advanced power settings → Sleep).

  To check the task itself, run:
  ```powershell
  Get-ScheduledTask -TaskName 'Job Hunter' | Get-ScheduledTaskInfo
  ```
  `LastRunTime` is the last time it ran, and `NumberOfMissedRuns` counts runs Windows skipped.
- **A scan started but there's no done line:** it was stopped partway through. Run `.\job-hunter.ps1 -DryRun` in a PowerShell window to see the error.
- **The log says the email was sent:** check your Spam folder. If the email is there, mark it "Not spam".

**The digest came at 12:00 instead of 10:00.** If the 10:00 scan fails, the digest isn't marked as sent, so the next scan sends it. Look in `runs.log` for what happened at 10:00.

**I set `digestHour` to 9 and it arrives at 10.** Scans run at even hours (08:00, 10:00, ...), and the digest goes out with the first scan at or after `digestHour`. To change the scan times, edit the hours in `schedule.ps1` and run it again.

**I re-ran `schedule.ps1` and nothing changed.** It replaces the existing task, so that's expected. To remove the task completely, run `Unregister-ScheduledTask -TaskName 'Job Hunter'`.

## Privacy

Everything personal stays on your machine and is excluded by `.gitignore`: the encrypted email password, `profile.json`, the tracker, the sent-jobs history, logs, and generated emails. The tracker server listens on `localhost` only.

## Notes

- The tool reads public job-board APIs and pages, with short delays between requests. It's meant for personal use.
- Job sites change their pages over time. When a source fails, the email lists it under "could not read", and the other sources still run.
- The emails and job topics are in Hebrew, since the target market is Israel.
