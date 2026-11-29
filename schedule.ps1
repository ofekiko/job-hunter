<#
  יוצר/מעדכן את המשימה המתוזמנת "Job Hunter": סריקה כל שעתיים בין 08:00 ל-22:00.
  (ההתראה המיידית יוצאת בכל סריקה; הסיכום היומי והתזכורת השבועית נשלחים פעם אחת לפי profile.json)
  להסרה:  Unregister-ScheduledTask -TaskName 'Job Hunter'
#>
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$action   = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$Here\job-hunter.ps1`"" -WorkingDirectory $Here
$triggers = foreach ($h in 8, 10, 12, 14, 16, 18, 20, 22) { New-ScheduledTaskTrigger -Daily -At ([datetime]::Today.AddHours($h)) }
# WakeToRun: מעיר את המחשב ממצב שינה כדי שהמייל יגיע בזמן. StartWhenAvailable: אם המחשב היה כבוי - רץ כשהוא נדלק.
$set      = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
            -RunOnlyIfNetworkAvailable -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName 'Job Hunter' -Action $action -Trigger $triggers -Settings $set -Description 'Student CS job scan: instant alerts, daily digest, weekly reminder' -Force | Out-Null
Write-Host "Scheduled: every 2 hours 08:00-22:00 (task 'Job Hunter'). Missed runs (PC off) run when it turns on." -ForegroundColor Green
