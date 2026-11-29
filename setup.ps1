<#
  הגדרה חד-פעמית:
   1. שומר את כתובת ה-Gmail ו-App Password (מוצפן ע"י Windows - רק המשתמש שלך במחשב הזה יכול לפענח).
   2. שולח מייל ניסיון עם כל המשרות הרלוונטיות הפתוחות כרגע.
   3. (אופציונלי) יוצר משימה מתוזמנת שמריצה את הסורק כל יום.
#>
$ErrorActionPreference = 'Stop'
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "`n=== Job Hunter setup ===`n"
Write-Host 'You need a Gmail App Password (not your normal password):'
Write-Host '  1. Turn on 2-Step Verification: https://myaccount.google.com/signinoptions/two-step-verification'
Write-Host '  2. Create an app password:      https://myaccount.google.com/apppasswords'
Write-Host "     (name it 'Job Hunter', copy the 16 characters)`n"

$email = Read-Host 'Gmail address'
$pass  = Read-Host 'App password (16 chars, input hidden)' -AsSecureString
[pscustomobject]@{ Email = $email.Trim(); Password = $pass } | Export-Clixml (Join-Path $Here 'mail-config.xml')
Write-Host "Saved (encrypted) to mail-config.xml`n" -ForegroundColor Green

Write-Host 'Running first scan and sending all current jobs...'
& (Join-Path $Here 'job-hunter.ps1') -All

$ans = Read-Host "`nRun automatically? (scans every 2 hours 08:00-22:00 for instant alerts; daily digest at digestHour in profile.json) [Y/n]"
if ($ans -notmatch '^[nN]') { & (Join-Path $Here 'schedule.ps1') }
Write-Host "`nDone."
