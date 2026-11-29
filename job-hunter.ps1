<#
  Job Hunter - סורק משרות סטודנט/ג'וניור במדעי המחשב בחברות ובלוחות דרושים, נותן לכל משרה נושא, ציון התאמה 1-10
  וטיפ לקו"ח, ושולח מיילים:
    * התראה מיידית על משרה חדשה עם ציון גבוה (alertScore ב-profile.json)
    * סיכום יומי של כל המשרות החדשות (digestHour)
    * תזכורת שבועית על משרות טובות שעוד פתוחות ולא טיפלת בהן (weeklyDay)
  ומעדכן טבלת מעקב tracker.csv (נפתחת ב-Excel) - בעמודה Status כותבים מה עשית עם המשרה.

  הרצה:
    .\job-hunter.ps1              # הרצה רגילה (ככה המשימה המתוזמנת מריצה)
    .\job-hunter.ps1 -DryRun      # בלי לשלוח מיילים ובלי לשמור מצב - רק דוחות מקומיים לבדיקה
    .\job-hunter.ps1 -All         # שולח עכשיו סיכום עם כל המשרות הפתוחות, לא רק חדשות
    .\job-hunter.ps1 -Weekly      # שולח עכשיו את התזכורת השבועית
#>
param(
  [switch]$DryRun,
  [switch]$All,
  [switch]$Weekly
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) JobHunter/1.0'
$Now = Get-Date
$today = $Now.ToString('yyyy-MM-dd')

# ---------------- יומן ריצות ----------------
# runs.log = שורה לכל ריצה (התחלה, מיילים, סיום/שגיאה). last-run.txt = כל הפלט של הריצה האחרונה.
$RunLog = Join-Path $Here 'runs.log'
function Add-RunLog($msg) { Add-Content -Path $RunLog -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg" -Encoding UTF8 }
trap { Add-RunLog "FATAL: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))"; try { Stop-Transcript | Out-Null } catch { }; break }
try { Start-Transcript -Path (Join-Path $Here 'last-run.txt') -Force | Out-Null } catch { }
Add-RunLog ("start" + $(if ($DryRun) { ' (dry run)' } elseif ($All) { ' (-All)' } else { '' }))

# WebClient עם הגבלת זמן - שאתר שלא עונה לא יתקע את כל הריצה
if (-not ('TimedWebClient' -as [type])) {
  Add-Type -TypeDefinition @'
public class TimedWebClient : System.Net.WebClient {
  public int TimeoutMs = 30000;
  protected override System.Net.WebRequest GetWebRequest(System.Uri address) {
    System.Net.WebRequest r = base.GetWebRequest(address);
    r.Timeout = TimeoutMs;
    System.Net.HttpWebRequest h = r as System.Net.HttpWebRequest;
    if (h != null) { h.ReadWriteTimeout = TimeoutMs; }
    return r;
  }
}
'@
}

# ---------------- סינון ----------------
$StudentRx  = '(?i)\b(student|intern|internship|working student|co-?op)\b|סטודנט|מתמחה|התמחות'
$PartTimeRx = '(?i)\bpart[- ]?time\b|משרה חלקית|משרת סטודנט'
$JuniorRx   = "(?i)\b(junior|jr\.?|entry[- ]level|new grad|graduate|graduates|college grad|early career|associate (software|engineer|developer|data))\b|ג'וניור|ג׳וניור|בוגר"
$ExcludeRx  = '(?i)\b(ph\.?d|postdoc|post-doc|doctoral|senior|sr\.|staff|principal|lead|manager|director|head of|vp|architect|' +
              'finance|financial|accounting|accountant|legal|lawyer|counsel|marketing|sales|account executive|bdr|sdr|recruit|recruiter|talent|' +
              'human resources|hr|payroll|procurement|purchasing|office|admin|administrative|welfare|logistics|warehouse|' +
              'mechanical|chemical|chemistry|materials|laser|optics|physicist|practical engineer(ing)?|technician|industrial waste|buyer|' +
              'graphic|art director|copywriter|content writer|customer success|customer support|tax|audit|paralegal)\b|' +
              'הנדסאי|כספים|שיווק|מכירות|מכירה|גיוס|משאבי אנוש|נציג|מוקדן|מוקד|מדריך|מורה|צ.אט|מלקט|פקיד|טלפן|מאבטח|שומר|סייר|קבלה|מזכיר|נדל.?ן|בטחוני|ביטחוני|מנהל|ראש צוות|בכיר|חשבונות|הנהלת|' +
              'מכונות|חשמלאי|מעבדה|כימיה|ביולוגיה|\b(bim|modeler)\b'
# תוכניות "הכשרה והשמה" - לא מסננים, אבל מורידים ציון ומזהירים
$SchemeRx   = '(?i)academy|infinity labs|john bryce|הכשרה'
# משרות מלוחות דרושים כלליים / משרה חלקית נחשבות רק אם הן בתחום טכני
$TechRx     = '(?i)software|developer|engineer|programmer|\bqa\b|automation|\bdata\b|analyst|devops|\bit\b|\bnoc\b|security|cyber|research|algorithm|\bweb\b|' +
              'front[- ]?end|back[- ]?end|full[- ]?stack|cloud|support engineer|tech support|פיתוח|מפתח|תוכנה|מתכנת|תכנות|בודק|בדיקות|אוטומציה|דאטה|נתונים|' +
              'סייבר|מערכות מידע|מחשוב|תמיכה טכנית|מדעי המחשב|אלגוריתם|הייטק|\bNOC\b|\bQA\b|\bIT\b'
$IsraelRx   = '(?i)israel|\bisr\b|\bIL\b|tel[- ]?aviv|herzliya|herzlia|haifa|jerusalem|petah|petach|ramat[- ]gan|ra.?anana|netanya|be.?er[- ]?sheva|' +
              'beersheba|yokneam|yoqneam|rehovot|hod hasharon|kfar saba|kiryat|qiryat|migdal|caesarea|or yehuda|airport city|modi.?in|rosh ha.?ayin|' +
              'bnei brak|holon|givatayim|ness ziona|nes ziona|lod|ashdod|ashkelon|yavne|tlv'

# ---------------- רשת ----------------
function Get-Text([string]$Url, [string]$Body = $null) {
  # ניסיון חוזר כשהשרת מבקש להאט (429) או נופל זמנית (5xx)
  foreach ($wait in 0, 5, 20, 45) {
    if ($wait) { Start-Sleep -Seconds $wait }
    try { return Get-TextOnce $Url $Body }
    catch {
      $code = 0
      $inner = $_.Exception.InnerException
      if ($inner -and $inner.Response) { $code = [int]$inner.Response.StatusCode }
      $timedOut = $inner -is [System.Net.WebException] -and $inner.Status -eq [System.Net.WebExceptionStatus]::Timeout
      if ($timedOut -and $wait -ge 5) { throw }            # פסק זמן פעמיים - מוותרים על האתר הזה הפעם
      if (-not $timedOut -and $code -ne 429 -and $code -lt 500) { throw }
      $last = $_
    }
  }
  throw $last
}
function Get-TextOnce([string]$Url, [string]$Body = $null) {
  $wc = New-Object TimedWebClient
  $wc.Encoding = [System.Text.Encoding]::UTF8
  $wc.Headers.Add('User-Agent', $UA)
  if ($Body) {
    $wc.Headers.Add('Content-Type', 'application/json')
    $wc.Headers.Add('Accept', 'application/json')
    return $wc.UploadString($Url, 'POST', $Body)
  }
  return $wc.DownloadString($Url)
}
function Get-Json([string]$Url, [string]$Body = $null) { (Get-Text $Url $Body) | ConvertFrom-Json }

function Get-PlainText($html) {
  $t = [System.Net.WebUtility]::HtmlDecode("$html")
  $t = $t -replace '(?is)<(script|style)[^>]*>.*?</\1>', ' ' -replace '<[^>]+>', ' '
  ([System.Net.WebUtility]::HtmlDecode($t) -replace '\s+', ' ').Trim()
}

# Desc = תיאור המשרה (אם הגיע כבר ברשימה). Detail = קוד שמביא את התיאור רק אם המשרה רלוונטית.
function New-Job($company, $title, $location, $url, $posted = '', $desc = '', [scriptblock]$detail = $null, $partTime = $false) {
  [pscustomobject]@{
    Company = $company; Title = ($title -replace '\s+', ' ').Trim(); Location = "$location".Trim(); Url = $url; Posted = "$posted"
    Category = ''; Desc = "$desc"; Detail = $detail; PartTime = [bool]$partTime; Topic = ''; Score = 0; Reasons = @(); Tip = ''
    Source = ''; RequireTech = $false; NoExp = $false; FirstSeen = $today
  }
}

# ---------------- מקורות ----------------
function Get-WorkdayJobs($c) {
  $base = "https://$($c.tenant).$($c.dc).myworkdayjobs.com"
  $api  = "$base/wday/cxs/$($c.tenant)/$($c.site)"
  $out = @{}
  foreach ($q in 'student Israel', 'intern Israel', 'junior Israel', 'graduate Israel', 'part time Israel') {
    for ($off = 0; $off -lt 100; $off += 20) {
      $body = @{ appliedFacets = @{}; limit = 20; offset = $off; searchText = $q } | ConvertTo-Json -Compress
      $r = Get-Json "$api/jobs" $body
      foreach ($p in $r.jobPostings) {
        if (-not $p.externalPath) { continue }
        $url = "$base/en-US/$($c.site)$($p.externalPath)"
        $loc = "$($p.locationsText)"
        # כשיש כמה מיקומים Workday כותב "2 Locations" - נשתמש בנתיב המשרה לזיהוי
        if ($loc -match 'Locations') { $loc = "$loc ($($p.externalPath.Split('/')[2]))" }
        $detailUrl = "$api$($p.externalPath)"
        $detail = { (Get-Json $detailUrl).jobPostingInfo.jobDescription }.GetNewClosure()
        $out[$url] = New-Job $c.name $p.title $loc $url $p.postedOn '' $detail ("$($p.timeType)" -match '(?i)part')
      }
      if ($off + 20 -ge [int]$r.total) { break }
    }
  }
  $out.Values
}

function Get-GreenhouseJobs($c) {
  $r = Get-Json "https://boards-api.greenhouse.io/v1/boards/$($c.board)/jobs"
  foreach ($j in $r.jobs) {
    $detailUrl = "https://boards-api.greenhouse.io/v1/boards/$($c.board)/jobs/$($j.id)"
    $detail = { (Get-Json $detailUrl).content }.GetNewClosure()
    New-Job $c.name $j.title $j.location.name $j.absolute_url ($j.updated_at -replace 'T.*', '') '' $detail
  }
}

function Get-AshbyJobs($c) {
  $r = Get-Json "https://api.ashbyhq.com/posting-api/job-board/$($c.board)"
  foreach ($j in $r.jobs) {
    $locs = @($j.location) + @($j.secondaryLocations | ForEach-Object { $_.location }) + @($j.address.postalAddress.addressCountry)
    New-Job $c.name $j.title (($locs | Where-Object { $_ }) -join ' / ') $j.jobUrl ($j.publishedAt -replace 'T.*', '') `
      ("$($j.descriptionPlain) $($j.descriptionHtml)") $null ("$($j.employmentType)" -match '(?i)part')
  }
}

function Get-LeverJobs($c) {
  $r = Get-Json "https://api.lever.co/v0/postings/$($c.board)?mode=json"
  foreach ($j in $r) {
    $desc = "$($j.descriptionPlain) " + (($j.lists | ForEach-Object { "$($_.text) $($_.content)" }) -join ' ') + " $($j.additionalPlain)"
    New-Job $c.name $j.text "$($j.categories.location) $($j.country)" $j.hostedUrl '' $desc $null ("$($j.categories.commitment)" -match '(?i)part')
  }
}

function Get-ComeetJobs($c) {
  $html = Get-Text "https://www.comeet.com/jobs/$($c.slug)/$($c.uid)"
  $m = [regex]::Match($html, 'COMPANY_POSITIONS_DATA\s*=\s*(\[.*?\]);\s*\r?\n')
  if (-not $m.Success) { throw 'Comeet data not found' }
  $arr = $m.Groups[1].Value | ConvertFrom-Json
  foreach ($j in $arr) {
    $loc = "$($j.location.name), $($j.location.city) $($j.location.country)"
    $desc = ($j.custom_fields.details | ForEach-Object { $_.value }) -join ' '
    New-Job $c.name $j.name $loc $j.url_comeet_hosted_page ($j.time_updated -replace 'T.*', '') $desc $null ("$($j.employment_type)" -match '(?i)part')
  }
}

function Get-AmazonJobs($c) {
  $out = @{}
  foreach ($q in 'student', 'intern', 'junior', 'graduate') {
    $r = Get-Json "https://www.amazon.jobs/en/search.json?base_query=$q&loc_query=Israel&country=ISR&result_limit=100"
    foreach ($j in $r.jobs) {
      $url = "https://www.amazon.jobs$($j.job_path)"
      $desc = "$($j.description) $($j.basic_qualifications) $($j.preferred_qualifications)"
      $out[$url] = New-Job $c.name $j.title $j.normalized_location $url $j.posted_date $desc
    }
  }
  $out.Values
}

function Get-MicrosoftJobs($c) {
  $out = @{}
  foreach ($q in 'student', 'intern') {
    Start-Sleep -Seconds 5
    $r = Get-Json "https://apply.careers.microsoft.com/api/pcsx/search?domain=microsoft.com&query=$q&location=Israel&start=0"
    foreach ($j in $r.data.positions) {
      $url = "https://apply.careers.microsoft.com/careers/job/$($j.id)"
      $posted = ''
      if ($j.postedTs) { $posted = ([DateTimeOffset]::FromUnixTimeSeconds([long]$j.postedTs)).ToString('yyyy-MM-dd') }
      $detailUrl = "https://apply.careers.microsoft.com/api/pcsx/position_details?domain=microsoft.com&position_id=$($j.id)"
      $detail = { Start-Sleep -Seconds 4; (Get-Json $detailUrl).data.jobDescription }.GetNewClosure()
      $out[$url] = New-Job $c.name $j.name ($j.locations -join ' / ') $url $posted '' $detail
    }
  }
  $out.Values
}

function Get-GoogleJobs($c) {
  $out = @{}
  $urls = 'https://www.google.com/about/careers/applications/jobs/results?location=Israel&target_level=INTERN_AND_APPRENTICE',
          'https://www.google.com/about/careers/applications/jobs/results?location=Israel&q=student',
          'https://www.google.com/about/careers/applications/jobs/results?location=Israel&target_level=EARLY'
  $ti = (Get-Culture).TextInfo
  foreach ($u in $urls) {
    $html = Get-Text $u
    foreach ($m in [regex]::Matches($html, 'jobs/results/(\d+)-([a-z0-9-]+)')) {
      $id = $m.Groups[1].Value
      if ($out.ContainsKey($id)) { continue }
      $url = "https://www.google.com/about/careers/applications/jobs/results/$id-$($m.Groups[2].Value)"
      $title = $ti.ToTitleCase(($m.Groups[2].Value -replace '-', ' ')) -replace '\bIi\b', 'II' -replace '\bAi\b', 'AI' -replace '\bSoc\b', 'SoC' -replace '\bRtl\b', 'RTL' -replace '\bCad\b', 'CAD'
      $detail = {
        $t = Get-PlainText (Get-Text $url)
        $i = $t.IndexOf('Minimum qualifications')
        if ($i -ge 0) { $t.Substring($i, [Math]::Min(4000, $t.Length - $i)) } else { $t }
      }.GetNewClosure()
      $j = New-Job $c.name $title 'Israel' $url '' '' $detail
      # עמוד גוגל כבר מסונן לרמת סטודנט/כניסה
      $j.Category = if ($u -match 'EARLY') { 'junior' } else { 'student' }
      $out[$id] = $j
    }
  }
  $out.Values
}

# לוח "דרושים" - הנתונים מוטמעים בעמוד החיפוש (__NEXT_DATA__)
function Get-DrushimJobs($c) {
  $out = @{}
  $urls = @($c.keywords | ForEach-Object { 'https://www.drushim.co.il/jobs/search/' + [uri]::EscapeDataString($_) + '/' }) + @($c.extraUrls)
  foreach ($u in $urls) {
    Start-Sleep -Milliseconds 800
    $html = Get-Text $u
    $m = [regex]::Match($html, '(?s)<script id="__NEXT_DATA__"[^>]*>(.*?)</script>')
    if (-not $m.Success) { continue }
    $data = $m.Groups[1].Value | ConvertFrom-Json
    $q = $data.props.pageProps.dehydratedState.queries | Where-Object { $_.queryKey[0] -eq 'search-results' } | Select-Object -First 1
    if (-not $q) { continue }
    foreach ($j in $q.state.data.pages[0].jobs) {
      $url = 'https://www.drushim.co.il' + $j.jobUrl
      if ($out.ContainsKey($url)) { continue }
      $job = New-Job "$($j.companyName) (דרושים)" $j.title "$(@($j.cities) -join ' / '), Israel" $url ("$($j.publishedAtIso)" -replace 'T.*', '') `
        "$($j.description)" $null ("$($j.scope)" -match 'חלקית')
      $job.RequireTech = $true
      $job.NoExp = ([int]$j.experienceId -eq 1)
      $out[$url] = $job
    }
  }
  $out.Values
}

# אתר הקריירה של בר-אילן (TopMatch)
function Get-TopMatchJobs($c) {
  $r = Get-Json "https://careers.topmatch.co.il/CandidateAPI/api//position/Search/$($c.guid)" '{}'
  foreach ($p in $r.positions) {
    $url = "https://careers.topmatch.co.il/$($c.slug)/redmatch-apply/redmatch.apply.html?compPositionID=$($p.compPositionID)"
    $job = New-Job $c.name $p.jobTitleText "$($p.location), Israel" $url ("$($p.activationDate)" -replace 'T.*', '') "$($p.description)"
    $job.RequireTech = $true
    $job
  }
}

# ---------------- סיווג ----------------
function Set-Category($j) {
  $t = $j.Title
  if ($t -match $ExcludeRx) { return $null }
  if ($j.Location -and $j.Location -notmatch $IsraelRx) { return $null }
  if ($j.RequireTech -and $t -notmatch $TechRx) { return $null }
  if (-not $j.Category) {
    if ($t -match $StudentRx)    { $j.Category = 'student' }
    elseif ($t -match $JuniorRx) { $j.Category = 'junior' }
    elseif (($j.PartTime -or $t -match $PartTimeRx) -and $t -match $TechRx) { $j.Category = 'student' }
    elseif ($j.NoExp -and $t -match $TechRx) { $j.Category = 'junior' }
    else { return $null }
  }
  $j
}

# ---------------- נושא + ציון + טיפ ----------------
$Topics = @(
  @{ Name = 'חומרה / אימות שבבים';      Fit = -1; Rx = '(?i)verification|validation|\bchip\b|\brtl\b|asic|\bsoc\b|silicon|vlsi|\bcad\b|physical design|hardware|si/pi|packaging|electrical|electronic|circuit|חומרה|שבבים|אלקטרוניקה' }
  @{ Name = 'Embedded / Firmware';       Fit = 0;  Rx = '(?i)embedded|firmware|kernel|driver|bsp|משובץ' }
  @{ Name = 'סייבר / מחקר אבטחה';        Fit = 0;  Rx = '(?i)security|cyber|threat|malware|vulnerab|penetration|סייבר|אבטחת מידע' }
  @{ Name = 'QA / אוטומציה';             Fit = 2;  Rx = '(?i)\bqa\b|automation|\btest|quality|בודק|בדיקות|אוטומציה' }
  @{ Name = 'דאטה / AI / אלגוריתמיקה';   Fit = 1;  Rx = '(?i)\bdata\b|machine learning|\bml\b|\bai\b|algorithm|research|scientist|nlp|vision|analyst|דאטה|נתונים|אלגוריתם|מחקר' }
  @{ Name = 'DevOps / IT / תשתיות';      Fit = 1;  Rx = '(?i)devops|\bnoc\b|\bit\b|infrastructure|cloud|\bsre\b|network|system integration|support engineer|sysadmin|מחשוב|תמיכה טכנית|תשתיות|רשתות|מערכות מידע' }
  @{ Name = 'פיתוח Frontend / Web';      Fit = 2;  Rx = '(?i)front[- ]?end|\bui\b|\bweb\b|react|ממשקים' }
  @{ Name = 'פיתוח תוכנה';               Fit = 2;  Rx = '(?i)software|developer|programmer|back[- ]?end|full[- ]?stack|\bsw\b|engineer|פיתוח|מפתח|תוכנה|מתכנת|תכנות' }
)
# טיפים אישיים (קורסים / ניסיון) מגיעים מ-profile.json: topicTips + experienceTips
$NumWords = @{ one = 1; two = 2; three = 3; four = 4; five = 5; six = 6 }
function Test-Word($text, $rx) { $text -match "(?i)(?<![\w+#])$rx(?![\w+#])" }
function Format-Skill($rx) { "$rx".Split('|')[0].Replace('\+', '+').Replace('(\.js)?', '').Replace('\w*', '').Replace('(lang)?', '').Replace('?', '').Replace('[- ]', ' ') }

function Set-Score($j, $me) {
  $t = $j.Title
  $d = Get-PlainText $j.Desc
  $all = "$t $d"
  $reasons = New-Object System.Collections.ArrayList
  $score = if ($j.Category -eq 'student') { 5 } else { 3 }
  if ($j.Category -eq 'junior') { [void]$reasons.Add('משרת בוגרים - לרוב מחפשים תואר גמור') }

  # נושא - לפי הכותרת, ואם לא נמצא אז לפי הנושא שהכי מוזכר בתיאור
  $topic = $Topics | Where-Object { $t -match $_.Rx } | Select-Object -First 1
  $fromDesc = $false
  if (-not $topic) {
    $topic = $Topics | ForEach-Object { [pscustomobject]@{ T = $_; N = [regex]::Matches($d, $_.Rx).Count } } |
             Where-Object { $_.N -gt 0 } | Sort-Object N -Descending | Select-Object -First 1 | ForEach-Object { $_.T }
    $fromDesc = $true
  }
  if ($topic) {
    $j.Topic = $topic.Name
    $fit = $topic.Fit
    if ($topic.Fit -lt 0 -and ($fromDesc -or $t -match '(?i)software|\bsw\b|automation')) { $fit = 0 }   # למשל "Chip Validation Software Student"
    $score += $fit
    if ($fit -ge 2) { [void]$reasons.Add('תחום שמתאים לניסיון שלך') }
    elseif ($fit -lt 0) { [void]$reasons.Add('תחום חומרה - פחות מתאים לרקע תוכנה') }
  } else { $j.Topic = 'אחר'; $score -= 1 }

  # דרישת תואר מתקדם
  $wantsGrad = $all -match '(?i)(m\.?sc|master.?s|ph\.?d)\s*(student|candidate|degree|program)|(pursuing|enrolled).{0,30}(m\.?sc|master|ph\.?d)|תואר שני|דוקטורט'
  $wantsBsc  = $all -match '(?i)b\.?sc|bachelor|undergrad|תואר ראשון'
  if ($wantsGrad -and -not $wantsBsc) { $score -= 3; [void]$reasons.Add('מחפשים סטודנט לתואר שני/דוקטורט') }
  elseif ($wantsGrad) { $score -= 1; [void]$reasons.Add('יתרון לתואר שני') }
  if ($all -match '(?i)computer science|מדעי המחשב|\bCS\b') { $score += 1; [void]$reasons.Add('מבקשים מדעי המחשב') }
  elseif ($all -match '(?i)electrical engineering|computer engineering|הנדסת חשמל' -and $all -notmatch '(?i)computer science|software') {
    $score -= 1; [void]$reasons.Add('מבקשים הנדסת חשמל')
  }

  # כמה זמן נשאר עד סוף התואר
  $mm = [regex]::Match($all, '(?i)(\d(?:\.5)?|one|two|three|four|five|six)\s*(?:\+\s*)?(?:more\s+)?(years?|semesters?)\s*(?:of\s+(?:studies|study|degree)\s*)?(?:left|remaining|before graduation|until graduation|to graduat)')
  if ($mm.Success) {
    $n = $mm.Groups[1].Value.ToLower(); $n = if ($NumWords.ContainsKey($n)) { $NumWords[$n] } else { [double]$n }
    $sem = if ($mm.Groups[2].Value -match '(?i)year') { $n * 2 } else { $n }
    if ($sem -le $me.semestersLeft) { $score += 1; [void]$reasons.Add("דורשים $($mm.Value.Trim()) - מתאים לך") }
    else { $score -= 3; [void]$reasons.Add("דורשים $($mm.Value.Trim()) - נשארו לך רק $($me.semestersLeft) סמסטרים") }
  }

  # ניסיון שנדרש
  # 2-10 שנים בלבד: מספרים גדולים יותר הם כמעט תמיד תיאור החברה ("more than 25 years of experience in AI")
  $ems = @([regex]::Matches($all, '(?i)(\d+)\s*\+?\s*(?:-\s*\d+\s*)?years?\s+of\s+(?:\w+\s+){0,3}experience') | Where-Object { [int]$_.Groups[1].Value -ge 2 -and [int]$_.Groups[1].Value -le 10 })
  if ($ems.Count) { $yrs = $ems[0].Groups[1].Value; $score -= 2; [void]$reasons.Add("דורשים $yrs+ שנות ניסיון") }

  # ממוצע - לא מסננים לפי ממוצע, רק מורידים קצת בציון, ובכלל לא כשהדרישה קרובה לממוצע שלך
  $gm = [regex]::Match($all, '(?i)(gpa|grade average|average grade|ממוצע)[^0-9]{0,25}(\d{2})')
  if ($gm.Success) {
    $req = [int]$gm.Groups[2].Value
    if ($req -gt $me.gpa + 3) { $score -= 2; [void]$reasons.Add("מבקשים ממוצע $req+ (שווה לנסות בכל זאת)") }
    elseif ($req -gt $me.gpa) { [void]$reasons.Add("מבקשים ממוצע $req+ - קרוב לשלך, שווה להגיש") }
  }

  # כישורים מהקו"ח
  $have = @($me.skills | Where-Object { Test-Word $all $_ })
  if ($have.Count -ge 5) { $score += 2 } elseif ($have.Count -ge 3) { $score += 1 }
  if ($have.Count -ge 3) { [void]$reasons.Add('כישורים תואמים: ' + (($have | Select-Object -First 5 | ForEach-Object { Format-Skill $_ }) -join ', ')) }
  $miss = @($me.missingSkills | Where-Object { Test-Word $all $_ })
  if ($miss.Count -ge 2) { $score -= 1; [void]$reasons.Add('דורשים ' + (($miss | Select-Object -First 3 | ForEach-Object { Format-Skill $_ }) -join ', ') + ' שאין בקו"ח') }

  # סוגי משרות שסימנת בעבר כ"לא מעניין" (profile.json -> dislikes)
  foreach ($dl in @($me.dislikes)) {
    if ($dl.pattern -and $t -match "(?i)$($dl.pattern)") { $score += [int]$dl.penalty; [void]$reasons.Add($dl.reason) }
  }

  # תוכניות הכשרה
  if ("$($j.Company) $t" -match $SchemeRx) { $score -= 2; [void]$reasons.Add('תוכנית "הכשרה והשמה" - לבדוק שאין תשלום או התחייבות לפני שנרשמים') }

  # תחרות ומיקום
  if ($me.veryCompetitive -contains $j.Company) { $score -= 1; [void]$reasons.Add('חברה עם תחרות גבוהה מאוד') }
  $far = @($me.farLocations | Where-Object { $j.Location -match "(?i)$_" })
  # מורידים רק אם כל המיקומים רחוקים - "רמת גן / חיפה" נחשב קרוב
  $nearRx = '(?i)tel[- ]?aviv|herzliya|ra.?anana|petah|petach|ramat[- ]gan|givatayim|bnei brak|holon|bat yam|rishon|or yehuda|kfar saba|hod hasharon|rosh ha.?ayin|airport city|ramat hasharon|' +
            'תל אביב|הרצליה|רעננה|פתח תקו?וה|רמת גן|גבעתיים|בני ברק|חולון|בת ים|ראשון לציון|אור יהודה|כפר סבא|הוד השרון|ראש העין|קריית אונו|קרית אונו|רמת השרון|אזור|יהוד'
  if ($far.Count -and $j.Location -notmatch $nearRx) { $score -= 1; [void]$reasons.Add('רחוק ממרכז הארץ') }

  $j.Score = [Math]::Max(1, [Math]::Min(10, [int][Math]::Round($score)))
  $j.Reasons = @($reasons)
  $j.Tip = Get-Tip $j $all $me
}

# מה כדאי להבליט בקו"ח / במכתב המקדים עבור המשרה הזו
function Get-Tip($j, $all, $me) {
  $tips = New-Object System.Collections.ArrayList
  $best = $me.projects | ForEach-Object {
    $p = $_; $hits = @($p.keywords | Where-Object { Test-Word $all $_ })
    [pscustomobject]@{ Name = $p.name; Hits = $hits }
  } | Where-Object { $_.Hits.Count -gt 0 } | Sort-Object { $_.Hits.Count } -Descending | Select-Object -First 1
  if ($best) { [void]$tips.Add("להבליט את $($best.Name) (" + (($best.Hits | Select-Object -First 3 | ForEach-Object { Format-Skill $_ }) -join ', ') + ')') }
  # קורס / נושא מהקו"ח שמתאים לתחום המשרה
  $topicTip = if ($me.topicTips) { $me.topicTips.PSObject.Properties | Where-Object { $_.Name -eq $j.Topic } | Select-Object -First 1 } else { $null }
  if ($topicTip) { [void]$tips.Add("להזכיר $($topicTip.Value)") }
  # ניסיון מהקו"ח שמתאים למשהו שהמשרה מבקשת (למשל הוראה -> תקשורת, משמרות -> עבודה תחת לחץ)
  foreach ($et in @($me.experienceTips)) { if ($et.rx -and $all -match "(?i)$($et.rx)") { [void]$tips.Add($et.tip) } }
  $learn = @($me.learnSkills | Where-Object { ($me.skills -notcontains $_) -and (Test-Word $all $_) })
  if ($learn.Count) { [void]$tips.Add('מוזכר במשרה ולא מופיע בקו"ח: ' + (($learn | Select-Object -First 4 | ForEach-Object { Format-Skill $_ }) -join ', ') + ' - כדאי להכיר לפני ראיון') }
  $tips -join ' · '
}

# ---------------- ריצה ----------------
$cfg = Get-Content (Join-Path $Here 'companies.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$me  = Get-Content (Join-Path $Here 'profile.json')   -Raw -Encoding UTF8 | ConvertFrom-Json
$jobs = New-Object System.Collections.ArrayList
$errors = New-Object System.Collections.ArrayList
$failedSources = @{}

foreach ($c in $cfg.companies) {
  Write-Host ("{0,-32}" -f $c.name) -NoNewline
  try {
    $found = switch ($c.type) {
      'workday'    { Get-WorkdayJobs $c }
      'greenhouse' { Get-GreenhouseJobs $c }
      'ashby'      { Get-AshbyJobs $c }
      'lever'      { Get-LeverJobs $c }
      'comeet'     { Get-ComeetJobs $c }
      'amazon'     { Get-AmazonJobs $c }
      'microsoft'  { Get-MicrosoftJobs $c }
      'google'     { Get-GoogleJobs $c }
      'drushim'    { Get-DrushimJobs $c }
      'topmatch'   { Get-TopMatchJobs $c }
      default      { throw "unknown type $($c.type)" }
    }
    $kept = @($found | ForEach-Object { $_.Source = $c.name; Set-Category $_ } | Where-Object { $_ })
    foreach ($j in $kept) {
      if (-not $j.Desc -and $j.Detail) {
        try { $j.Desc = & $j.Detail } catch { }   # בלי תיאור - הציון יתבסס על הכותרת בלבד
      }
      Set-Score $j $me
      [void]$jobs.Add($j)
    }
    Write-Host ("{0,4} total  {1,3} relevant" -f @($found).Count, $kept.Count)
  } catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Yellow
    [void]$errors.Add("$($c.name): $($_.Exception.Message)")
    $failedSources[$c.name] = $true
  }
}

# ---------------- מצב: מה כבר נשלח ----------------
$seenFile  = Join-Path $Here 'seen.json'
$stateFile = Join-Path $Here 'state.json'
$seen = @{}
if (Test-Path $seenFile) {
  foreach ($p in (Get-Content $seenFile -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties) {
    if ($p.Value -is [string]) { $seen[$p.Name] = @{ first = $p.Value; digested = $true; alerted = $true } }   # פורמט ישן
    else { $seen[$p.Name] = @{ first = $p.Value.first; digested = [bool]$p.Value.digested; alerted = [bool]$p.Value.alerted } }
  }
}
$state = @{ lastDigest = ''; lastWeekly = '' }
if (Test-Path $stateFile) { (Get-Content $stateFile -Raw -Encoding UTF8 | ConvertFrom-Json).PSObject.Properties | ForEach-Object { $state[$_.Name] = $_.Value } }

$newUrls = @{}
foreach ($j in $jobs) {
  if (-not $seen.ContainsKey($j.Url)) { $seen[$j.Url] = @{ first = $today; digested = $false; alerted = $false }; $newUrls[$j.Url] = $true }
  $j.FirstSeen = $seen[$j.Url].first
}
Write-Host "`nRelevant now: $($jobs.Count)   New: $($newUrls.Count)   Errors: $($errors.Count)"

# ---------------- טבלת מעקב (Excel) ----------------
$trackerFile = Join-Path $Here 'tracker.csv'
function Read-Tracker {
  if (-not (Test-Path $trackerFile)) { return @() }
  $bytes = [IO.File]::ReadAllBytes($trackerFile)
  # Excel לפעמים שומר בקידוד Windows-1255 ולא UTF-8
  try { $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) } catch { $text = [Text.Encoding]::GetEncoding(1255).GetString($bytes) }
  $text = $text.TrimStart([char]0xFEFF)
  $delim = if (($text.Split("`n")[0]) -match ';' -and ($text.Split("`n")[0]) -notmatch ',') { ';' } else { ',' }
  @($text | ConvertFrom-Csv -Delimiter $delim)
}
# עמודות קבועות: StatusDate = מתי שונה הסטטוס, FollowUpSent / ClosedNotified = מתי נשלחה תזכורת מעקב / הודעה שהמשרה נסגרה
$TrackerCols = 'Status', 'Notes', 'Score', 'Company', 'Position', 'Topic', 'Location', 'FirstSeen', 'Open', 'Tip', 'Why', 'StatusDate', 'FollowUpSent', 'ClosedNotified', 'Url', 'Source'
$tracker = [ordered]@{}
foreach ($r in (Read-Tracker)) {
  if (-not $r.Url) { continue }
  $r = $r | Select-Object $TrackerCols
  # סטטוס שסומן לפני שהיתה עמודת תאריך - מתחילים לספור מהיום
  if ("$($r.Status)".Trim() -and -not "$($r.StatusDate)".Trim()) { $r.StatusDate = $today }
  $tracker[$r.Url] = $r
}
$currentByUrl = @{}; foreach ($j in $jobs) { $currentByUrl[$j.Url] = $j }

foreach ($j in $jobs) {
  $old = $tracker[$j.Url]
  $tracker[$j.Url] = [pscustomobject][ordered]@{
    Status = if ($old) { $old.Status } else { '' }; Notes = if ($old) { $old.Notes } else { '' }
    Score = $j.Score; Company = $j.Company; Position = $j.Title; Topic = $j.Topic; Location = $j.Location
    FirstSeen = $j.FirstSeen; Open = 'yes'; Tip = $j.Tip; Why = ($j.Reasons -join ' · ')
    StatusDate = if ($old) { $old.StatusDate } else { '' }; FollowUpSent = if ($old) { $old.FollowUpSent } else { '' }
    ClosedNotified = if ($old) { $old.ClosedNotified } else { '' }
    Url = $j.Url; Source = $j.Source
  }
}
foreach ($url in @($tracker.Keys)) {
  $r = $tracker[$url]
  # משרה שלא הופיעה בסריקה = נסגרה (אלא אם המקור שלה נכשל הפעם)
  if (-not $currentByUrl.ContainsKey($url) -and -not $failedSources.ContainsKey("$($r.Source)")) { $r.Open = 'no' }
}
function Get-Status($url) { if ($tracker.Contains($url)) { "$($tracker[$url].Status)".Trim() } else { '' } }

# משרות שהגשת אליהן: תזכורת מעקב אחרי X ימים בלי שינוי, והודעה כשהמשרה ירדה מהאתר
$AppliedRx = '(?i)^(הגשתי|applied)$'
$followDays = if ($me.followUpDays) { [int]$me.followUpDays } else { 12 }
$followUps = @($tracker.Values | Where-Object {
  "$($_.Status)".Trim() -match $AppliedRx -and $_.Open -eq 'yes' -and -not "$($_.FollowUpSent)".Trim() -and
  "$($_.StatusDate)".Trim() -and ($Now - [datetime]$_.StatusDate).TotalDays -ge $followDays })
# בדרושים רואים רק את העמוד הראשון של כל חיפוש, אז משרה שנעלמה משם לא בהכרח נסגרה
$closedApplied = @($tracker.Values | Where-Object {
  "$($_.Status)".Trim() -match $AppliedRx -and $_.Open -eq 'no' -and -not "$($_.ClosedNotified)".Trim() -and $_.Source -ne 'Drushim' })

# ---------------- HTML ----------------
function Esc($s) { [System.Net.WebUtility]::HtmlEncode("$s") }
function Get-ScoreColor([int]$s) { if ($s -ge 8) { '#15803d' } elseif ($s -ge 6) { '#65a30d' } elseif ($s -ge 4) { '#ca8a04' } else { '#9ca3af' } }
function Get-Section($title, $list, [switch]$DaysOpen) {
  if (-not $list -or @($list).Count -eq 0) { return '' }
  $rows = (@($list) | Sort-Object @{ Expression = 'Score'; Descending = $true }, Company, Title | ForEach-Object {
    $isNew = if ($newUrls.ContainsKey($_.Url) -and ($All -or $DaysOpen)) { ' <span style="background:#16a34a;color:#fff;border-radius:4px;padding:0 5px;font-size:11px">NEW</span>' } else { '' }
    $why = if ($_.Reasons.Count) { "<div dir='rtl' style='color:#6b7280;font-size:12px;margin-top:2px'>" + (Esc ($_.Reasons -join ' · ')) + "</div>" } else { '' }
    $tip = if ($_.Tip) { "<div dir='rtl' style='color:#1e40af;font-size:12px;margin-top:2px'>💡 " + (Esc $_.Tip) + "</div>" } else { '' }
    $when = if ($DaysOpen) { $days = [int]($Now - [datetime]$_.FirstSeen).TotalDays; "פתוחה $days ימים" } else { $_.Posted }
    $td = "padding:7px 10px;border-bottom:1px solid #eee;vertical-align:top"
    "<tr><td style='$td;text-align:center'><span style='display:inline-block;min-width:26px;background:$(Get-ScoreColor $_.Score);color:#fff;border-radius:6px;padding:2px 4px;font-weight:bold'>$($_.Score)</span></td>" +
    "<td style='$td;white-space:nowrap' dir='auto'><b>$(Esc $_.Company)</b></td>" +
    "<td style='$td' dir='auto'><a href='$(Esc $_.Url)' style='color:#1d4ed8;text-decoration:none'>$(Esc $_.Title)</a>$isNew$why$tip</td>" +
    "<td style='$td;font-size:13px' dir='rtl'>$(Esc $_.Topic)</td>" +
    "<td style='$td;color:#666;font-size:13px' dir='auto'>$(Esc $_.Location)</td>" +
    "<td style='$td;color:#666;font-size:13px;white-space:nowrap' dir='auto'>$(Esc $when)</td></tr>"
  }) -join "`n"
  $th = "text-align:left;padding:6px 10px;font-size:12px;color:#6b7280;border-bottom:2px solid #ddd"
  "<h2 style='font-size:17px;margin:24px 0 8px'>$title ($(@($list).Count))</h2>" +
  "<table dir='ltr' style='border-collapse:collapse;width:100%;font-size:14px'>" +
  "<tr><th style='$th'>Score</th><th style='$th'>Company</th><th style='$th'>Position</th><th style='$th'>Topic</th><th style='$th'>Location</th><th style='$th'>$(if ($DaysOpen) { 'Open' } else { 'Posted' })</th></tr>$rows</table>"
}
function Get-Page($headline, $sub, $body, [switch]$Footer) {
  $manual = ($cfg.manual | ForEach-Object { "<a href='$(Esc $_.url)' style='color:#1d4ed8'>$(Esc $_.name)</a>" }) -join ' &middot; '
  $errHtml = if ($errors.Count) { "<p style='color:#b45309;font-size:12px'>לא הצלחתי לקרוא: " + (Esc ($errors -join ' | ')) + "</p>" } else { '' }
  $foot = if ($Footer) { "<h2 style='font-size:17px;margin:24px 0 8px'>🔎 לבדוק ידנית</h2><p style='font-size:14px'>$manual</p>$errHtml" } else { '' }
@"
<html><head><meta charset="utf-8"></head>
<body style="font-family:Segoe UI,Arial,sans-serif;max-width:1000px;margin:auto;color:#111">
<div dir="rtl"><h1 style="font-size:21px;margin-bottom:4px">$headline</h1><p style="color:#666;margin-top:0">$sub</p></div>
$body
<div dir="rtl">$foot
<p style="color:#888;font-size:12px;margin-top:24px">הציון (1-10) הוא הערכה אוטומטית לפי הקו"ח שלך (profile.json). 💡 = מה כדאי להבליט בקו"ח/במכתב. את מה שעשית עם כל משרה מסמנים בטבלת המעקב - קיצור הדרך "Job Tracker" בשולחן העבודה.</p></div>
</body></html>
"@
}
# סעיף "ההגשות שלך" במייל היומי: תזכורות מעקב + משרות שהגשת אליהן ונסגרו
function Get-ApplicationsSection {
  if (-not $followUps.Count -and -not $closedApplied.Count) { return '' }
  $td = "padding:7px 10px;border-bottom:1px solid #eee;vertical-align:top"
  $out = "<div dir='rtl'><h2 style='font-size:17px;margin:24px 0 8px'>📬 ההגשות שלך</h2>"
  if ($followUps.Count) {
    $rows = ($followUps | ForEach-Object {
      $days = [int]($Now - [datetime]$_.StatusDate).TotalDays
      "<tr><td style='$td;white-space:nowrap' dir='auto'><b>$(Esc $_.Company)</b></td><td style='$td' dir='auto'><a href='$(Esc $_.Url)' style='color:#1d4ed8;text-decoration:none'>$(Esc $_.Position)</a></td><td style='$td;color:#666;white-space:nowrap'>הגשת לפני $days ימים</td></tr>"
    }) -join ''
    $out += "<p style='font-size:14px;margin:4px 0'>⏳ <b>עברו $followDays+ ימים בלי עדכון</b> - זה הזמן לשלוח הודעה קצרה למגייס/ת או לעובד/ת בצוות בלינקדאין:</p>" +
            "<table style='border-collapse:collapse;width:100%;font-size:14px'>$rows</table>" +
            "<p dir='ltr' style='font-size:12.5px;color:#374151;background:#f3f4f6;border-radius:6px;padding:8px 10px;margin:6px 0 12px'>" +
            (Esc $(if ($me.followUpMessage) { $me.followUpMessage } else { "Hi [name], I recently applied to the [position] role and wanted to say I'm very interested. I'd be glad to share more about my background. Thanks!" })) + "</p>"
  }
  if ($closedApplied.Count) {
    $rows = ($closedApplied | ForEach-Object {
      "<tr><td style='$td;white-space:nowrap' dir='auto'><b>$(Esc $_.Company)</b></td><td style='$td' dir='auto'>$(Esc $_.Position)</td></tr>"
    }) -join ''
    $out += "<p style='font-size:14px;margin:4px 0'>🔒 <b>משרות שהגשת אליהן וירדו מהאתר</b> - כנראה אוישו או שהתהליך התקדם. אם לא חזרו אליך, אפשר לעדכן בטבלה ל'נדחיתי' ולהתמקד בשאר:</p>" +
            "<table style='border-collapse:collapse;width:100%;font-size:14px'>$rows</table>"
  }
  $out + '</div>'
}
function Save-Html($name, $html) { [IO.File]::WriteAllText((Join-Path $Here $name), $html, (New-Object System.Text.UTF8Encoding $true)) }

function Send-Mail($subject, $html) {
  if ($DryRun) { Write-Host "  [DryRun] would send: $subject" -ForegroundColor Cyan; return }
  $secretFile = Join-Path $Here 'mail-config.xml'
  if (-not (Test-Path $secretFile)) { throw 'Missing mail-config.xml - run setup.ps1 first.' }
  $mc = Import-Clixml $secretFile   # הסיסמה מוצפנת ע"י Windows ונקראת רק במשתמש הזה
  $msg = New-Object System.Net.Mail.MailMessage
  $msg.From = $mc.Email
  $msg.To.Add($mc.Email)
  $msg.Subject = $subject
  $msg.SubjectEncoding = [System.Text.Encoding]::UTF8
  $msg.Body = $html
  $msg.BodyEncoding = [System.Text.Encoding]::UTF8
  $msg.IsBodyHtml = $true
  $smtp = New-Object System.Net.Mail.SmtpClient('smtp.gmail.com', 587)
  $smtp.EnableSsl = $true
  $smtp.Credentials = New-Object System.Net.NetworkCredential($mc.Email, $mc.Password)
  $smtp.Send($msg)
  Write-Host "  Email sent: $subject" -ForegroundColor Green
  Add-RunLog "email sent: $subject"
}

# ---------------- 1. התראה מיידית ----------------
$hot = @($jobs | Where-Object { $_.Score -ge $me.alertScore -and -not $seen[$_.Url].alerted -and -not $seen[$_.Url].digested })
if ($hot.Count -and -not $All) {   # ב- -All הכול נשלח בסיכום אחד, בלי מייל התראה נפרד
  $subj = if ($hot.Count -eq 1) { "🔥 Job Hunter: $($hot[0].Company) - $($hot[0].Title) (score $($hot[0].Score))" } else { "🔥 Job Hunter: $($hot.Count) new high-match jobs" }
  $html = Get-Page "🔥 משרה חדשה עם התאמה גבוהה - כדאי להגיש מהר" "$today &middot; משרות סטודנט נסגרות מהר" (Get-Section '🔥 High match' $hot)
  Save-Html 'last-alert.html' $html
  Send-Mail $subj $html
  foreach ($j in $hot) { $seen[$j.Url].alerted = $true }
}

# ---------------- 2. סיכום יומי ----------------
if ($All -or $DryRun -or ($Now.Hour -ge $me.digestHour -and $state.lastDigest -ne $today)) {
  $list = if ($All -or $DryRun) { @($jobs) } else { @($jobs | Where-Object { -not $seen[$_.Url].digested }) }
  $top = @($list | Where-Object Score -ge 7).Count
  $headline = if ($All -or $DryRun) { "Job Hunter &middot; כל המשרות הרלוונטיות הפתוחות ($($list.Count), מתוכן $($newUrls.Count) חדשות)" } else { "Job Hunter &middot; $($list.Count) משרות חדשות" }
  $sub = "$today &middot; נסרקו $($cfg.companies.Count) מקורות &middot; $($jobs.Count) משרות רלוונטיות פתוחות &middot; <b>$top עם ציון 7+</b>"
  $apps = Get-ApplicationsSection
  $appsNote = @()
  if ($followUps.Count) { $appsNote += "$($followUps.Count) to follow up" }
  if ($closedApplied.Count) { $appsNote += "$($closedApplied.Count) closed" }
  $appsSubj = if ($appsNote.Count) { ' | applications: ' + ($appsNote -join ', ') } else { '' }
  $body = $apps + (Get-Section '🎓 Student / Intern' @($list | Where-Object Category -eq 'student')) + (Get-Section '🌱 Junior / Graduate (worth applying anyway)' @($list | Where-Object Category -eq 'junior'))
  $html = Get-Page $headline $sub $body -Footer
  Save-Html 'last-report.html' $html
  if ($list.Count) { Send-Mail "Job Hunter: $($list.Count) student/junior CS jobs, $top with score 7+$appsSubj ($today)" $html }
  else {
    # יום בלי משרות חדשות - עדיין שולחים מייל קצר, שתדע שהסורק עובד, עם המשרות הטובות שעוד פתוחות
    $good = @($jobs | Where-Object { $_.Score -ge 7 -and -not (Get-Status $_.Url) })
    $goodHtml = if ($good.Count) { Get-Section '⭐ Still open, score 7+' $good -DaysOpen } else { "<p dir='rtl' style='color:#666'>טיפלת בכל המשרות הטובות שפתוחות כרגע 👏</p>" }
    $html = Get-Page "Job Hunter &middot; אין משרות חדשות היום" "$today &middot; נסרקו $($cfg.companies.Count) מקורות, הכול תקין" ($apps + $goodHtml) -Footer
    Save-Html 'last-report.html' $html
    Send-Mail "Job Hunter: no new jobs today$appsSubj ($today)" $html
  }
  if (-not $DryRun) {
    foreach ($r in $followUps)     { $r.FollowUpSent = $today }
    foreach ($r in $closedApplied) { $r.ClosedNotified = $today }
  }
  foreach ($j in $list) { $seen[$j.Url].digested = $true }
  $state.lastDigest = $today
}

# ---------------- 3. תזכורת שבועית ----------------
if ($Weekly -or $DryRun -or ($Now.DayOfWeek.ToString() -eq $me.weeklyDay -and $Now.Hour -ge $me.digestHour -and $state.lastWeekly -ne $today)) {
  $pending = @($jobs | Where-Object { $_.Score -ge $me.reminderMinScore -and -not (Get-Status $_.Url) })
  $statuses = @($tracker.Values | Where-Object { "$($_.Status)".Trim() } | Group-Object { "$($_.Status)".Trim() } | ForEach-Object { "$($_.Name): $($_.Count)" })
  $statLine = if ($statuses.Count) { 'בטבלת המעקב: ' + (Esc ($statuses -join ' · ')) } else { 'עוד לא סימנת אף משרה בטבלת המעקב (קיצור הדרך Job Tracker בשולחן העבודה)' }
  $html = Get-Page "⏰ תזכורת שבועית: $($pending.Count) משרות טובות שעוד פתוחות" "$today &middot; ציון $($me.reminderMinScore)+ ועדיין בלי סטטוס בטבלת המעקב &middot; $statLine" (Get-Section '⏰ Still open - not handled yet' $pending -DaysOpen)
  Save-Html 'last-weekly.html' $html
  if ($pending.Count) { Send-Mail "⏰ Job Hunter weekly: $($pending.Count) good jobs still open ($today)" $html }
  $state.lastWeekly = $today
}

# ---------------- שמירה ----------------
$rows = @($tracker.Values | Sort-Object @{ Expression = { $_.Open -eq 'yes' }; Descending = $true }, @{ Expression = { [int]$_.Score }; Descending = $true })
$csv = ($rows | Select-Object $TrackerCols | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
$trackerOut = if ($DryRun) { Join-Path $Here 'tracker-preview.csv' } else { $trackerFile }
try { [IO.File]::WriteAllText($trackerOut, $csv, (New-Object System.Text.UTF8Encoding $true)); Write-Host "Tracker saved: $trackerOut" }
catch { Write-Host "Tracker not updated (is it open in Excel?) - will update next run." -ForegroundColor Yellow }

$summary = "done in $([int]((Get-Date) - $Now).TotalSeconds)s: $($jobs.Count) relevant, $($newUrls.Count) new, $($errors.Count) source errors" + $(if ($errors.Count) { ' [' + (($errors | ForEach-Object { ($_ -split ':')[0] }) -join ', ') + ']' } else { '' })
if ($DryRun) { Add-RunLog "$summary (dry run)"; Write-Host 'DryRun: no email sent, nothing marked as seen.'; try { Stop-Transcript | Out-Null } catch { }; return }
[IO.File]::WriteAllText($seenFile, ($seen | ConvertTo-Json -Compress -Depth 3), (New-Object System.Text.UTF8Encoding $false))
[IO.File]::WriteAllText($stateFile, ($state | ConvertTo-Json -Compress), (New-Object System.Text.UTF8Encoding $false))
Add-RunLog $summary
try { Stop-Transcript | Out-Null } catch { }
