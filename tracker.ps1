<#
  טבלת המעקב - פותח את tracker.csv כעמוד בדפדפן (בלי Excel).
  שרת קטן שרץ רק על המחשב שלך (localhost) ונסגר לבד כשסוגרים את הלשונית.
  כל שינוי סטטוס/הערה נשמר מיד ל-tracker.csv, והסורק משתמש בזה לתזכורת השבועית.
#>
$ErrorActionPreference = 'Stop'
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$trackerFile = Join-Path $Here 'tracker.csv'
$pageFile = Join-Path $Here 'tracker.html'

function Read-Tracker {
  if (-not (Test-Path $trackerFile)) { return @() }
  $bytes = [IO.File]::ReadAllBytes($trackerFile)
  try { $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) } catch { $text = [Text.Encoding]::GetEncoding(1255).GetString($bytes) }
  $text = $text.TrimStart([char]0xFEFF)
  $delim = if (($text.Split("`n")[0]) -match ';' -and ($text.Split("`n")[0]) -notmatch ',') { ';' } else { ',' }
  @($text | ConvertFrom-Csv -Delimiter $delim)
}
function Save-Tracker($rows) {
  $csv = ($rows | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
  [IO.File]::WriteAllText($trackerFile, $csv, (New-Object System.Text.UTF8Encoding $true))
}
function Send-Response($ctx, [int]$code, [string]$type, [string]$body) {
  $bytes = [Text.Encoding]::UTF8.GetBytes($body)
  $ctx.Response.StatusCode = $code
  $ctx.Response.ContentType = "$type; charset=utf-8"
  $ctx.Response.Headers.Add('Cache-Control', 'no-store')
  $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
  $ctx.Response.Close()
}

# פורט פנוי
$listener = $null
foreach ($port in 8765..8775) {
  try {
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add("http://localhost:$port/")
    $listener.Start(); break
  } catch { $listener = $null }
}
if (-not $listener) { throw 'No free port between 8765 and 8775' }
$origin = "http://localhost:$port"
Write-Host "Job Tracker is open at $origin - it closes by itself when you close the browser tab." -ForegroundColor Green
Start-Process "$origin/"

$lastRequest = Get-Date
while ($listener.IsListening) {
  $task = $listener.GetContextAsync()
  while (-not $task.Wait(1000)) {
    # העמוד שולח "אני פה" כל 15 שניות. אם אין קול כשתי דקות - כל הלשוניות נסגרו, והשרת נסגר.
    if (((Get-Date) - $lastRequest).TotalSeconds -gt 120) { $listener.Stop(); exit }
  }
  $ctx = $task.Result
  $lastRequest = Get-Date
  $req = $ctx.Request
  $path = $req.Url.AbsolutePath
  try {
    if ($req.HttpMethod -eq 'POST') {
      # רק העמוד שלנו רשאי לשנות נתונים
      $o = $req.Headers['Origin']
      if ($o -and $o -ne $origin) { Send-Response $ctx 403 'text/plain' 'forbidden'; continue }
    }
    if ($path -eq '/' -and $req.HttpMethod -eq 'GET') {
      Send-Response $ctx 200 'text/html' ([IO.File]::ReadAllText($pageFile, [Text.Encoding]::UTF8))
    }
    elseif ($path -eq '/api/jobs' -and $req.HttpMethod -eq 'GET') {
      $rows = Read-Tracker
      Send-Response $ctx 200 'application/json' (ConvertTo-Json @($rows) -Depth 3 -Compress)
    }
    elseif ($path -eq '/api/update' -and $req.HttpMethod -eq 'POST') {
      $reader = New-Object IO.StreamReader($req.InputStream, [Text.Encoding]::UTF8)
      $u = $reader.ReadToEnd() | ConvertFrom-Json
      $rows = Read-Tracker
      $row = $rows | Where-Object { $_.Url -eq $u.url } | Select-Object -First 1
      if (-not $row) { Send-Response $ctx 404 'text/plain' 'not found'; continue }
      $newStatus = "$($u.status)"
      if ("$($row.Status)".Trim() -ne $newStatus.Trim()) {
        # שינוי סטטוס: שומרים תאריך (לתזכורת המעקב) ומאפסים תזכורות קודמות
        $today = (Get-Date).ToString('yyyy-MM-dd')
        $row | Add-Member -NotePropertyName StatusDate -NotePropertyValue $(if ($newStatus.Trim()) { $today } else { '' }) -Force
        $row | Add-Member -NotePropertyName FollowUpSent -NotePropertyValue '' -Force
      }
      $row.Status = $newStatus
      $row.Notes = "$($u.notes)"
      Save-Tracker $rows
      Send-Response $ctx 200 'application/json' '{"ok":true}'
    }
    elseif ($path -eq '/api/ping') { Send-Response $ctx 200 'text/plain' 'ok' }
    else { Send-Response $ctx 404 'text/plain' 'not found' }
  } catch {
    try { Send-Response $ctx 500 'text/plain' "$($_.Exception.Message)" } catch { }
  }
}
