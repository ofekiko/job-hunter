# Example profiles

Ready-made starting points for different CS directions. Pick the closest one, copy it to `profile.json` in the repo root, and edit it to match your own CV:

```powershell
copy examples\backend.json profile.json
```

| File | For students looking for |
|---|---|
| `backend.json` | Backend, full-stack and general software development |
| `qa-automation.json` | QA and test automation |
| `data-ai.json` | Data, machine learning and algorithm roles |
| `embedded-hardware.json` | Embedded, firmware and chip verification |

Then run a dry run and read `last-report.html` to see how jobs are scored for you:

```powershell
.\job-hunter.ps1 -DryRun
```

If the scores don't feel right, tune the fields below and run it again. See the main README's "Make it yours" section for what each field does.

## Tips

- **`skills` are regular expressions.** Escape special characters: `C\\+\\+`, `Node\\.?js`. A trailing `s?` matches the plural (`APIs?`).
- **`dislikes` works in both directions.** Each rule matches the job title. A negative `penalty` lowers the score, and a positive one raises it, so you can use it to push your favorite kind of role up.
- **`topicTips` keys must match the topic names exactly** (they are in Hebrew, for example `"QA / אוטומציה"`). The full list is in `$Topics` in `job-hunter.ps1`.
- **`missingSkills`** are skills that make a job a poor fit for you: a job that mentions two or more of them loses a point. **`learnSkills`** are skills you could pick up; they're mentioned in the CV tips but don't change the score.
