<# :
@echo off
set "ACHALAN_SELF=%~f0"
start "" powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command "& ([scriptblock]::Create((Get-Content -LiteralPath $env:ACHALAN_SELF -Raw -Encoding UTF8)))"
exit /b
#>
# Achalan PPT Live: watches the running PowerPoint slide show. When a question slide appears it opens
# that question in the live quiz (the same requests host.html sends) and closes it when time runs out
# or the slide changes. A question slide has four shapes named opt_ok_N / opt_no_N (N = 0..3).
# Keep this file UTF-8 without BOM and with CRLF line endings: it is both a batch file and PowerShell.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Net.Http, System.Windows.Forms, System.Drawing
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$script:Url = 'https://script.google.com/macros/s/AKfycbymFvpjfIX3Tn7DAw0oGu-p1Hy-auz_CSh-e2RbZ6xAh1tLzrh_SdLQqq_bGmm66mwo/exec'
$script:PinFile = Join-Path $env:LOCALAPPDATA 'AchalanQuiz\pin.txt'
$script:Http = New-Object System.Net.Http.HttpClient
$script:Http.Timeout = [TimeSpan]::FromSeconds(20)
$script:S = @{
  Pin = ''; On = $false; Secs = 60
  Asked = @{}; OpenKey = ''; Until = [datetime]::MinValue
  Job = $null; RetryAt = [datetime]::MinValue; HostAt = [datetime]::MinValue
  SeenKey = ''; SeenAt = [datetime]::MinValue; CacheKey = ''; CacheQ = $null
  Slide = ''; Msg = ''; Err = ''; Count = 0; NeedPin = $false; Check = $null
}

# ---------- PowerPoint ----------
function Get-PptApp {
  foreach ($id in 'PowerPoint.Application', 'KWPP.Application', 'WPP.Application') {
    try { return [Runtime.InteropServices.Marshal]::GetActiveObject($id) } catch { }
  }
  return $null
}

function Read-Question($slide, [string]$key) {
  $o = @('', '', '', ''); $ans = 0; $found = 0; $q = ''; $label = ''
  foreach ($sh in $slide.Shapes) {
    $name = [string]$sh.Name
    if ($name -match '^opt_(ok|no)_([0-3])$') {
      $ok = $Matches[1] -eq 'ok'; $i = [int]$Matches[2]
      $o[$i] = (([string]$sh.TextFrame.TextRange.Text) -replace '^\s*\(\d\)\s*', '' -replace '[\r\n\v]+', ' ').Trim()
      $found++
      if ($ok) { $ans = $i + 1 }
    }
    elseif ($name -like 'a_fly_qq_*') { $q = (([string]$sh.TextFrame.TextRange.Text) -replace '\r\n|[\r\v]', "`n").Trim() }
    elseif ($sh.HasTextFrame) {
      $t = ([string]$sh.TextFrame.TextRange.Text).Trim()
      if ($t -match '^ಪ್ರಶ್ನೆ\s*\d+\s*/\s*\d+$') { $label = $t }
    }
  }
  if ($found -ne 4 -or $ans -eq 0) { return $null }
  if (-not $q) { $q = $label }
  if (-not $label) { $label = 'ಪ್ರಶ್ನೆ' }
  return @{ Key = $key; Label = $label; Q = $q; O = $o; Ans = $ans }
}

# Returns @{Show; Key; Q}. Show is false when no slide show is running.
function Get-Current {
  $none = @{ Show = $false; Key = ''; Q = $null }
  $app = Get-PptApp
  if (-not $app) { return $none }
  try {
    if ($app.SlideShowWindows.Count -lt 1) { return $none }
    $w = $app.SlideShowWindows.Item(1)
    try { $slide = $w.View.Slide } catch { return @{ Show = $true; Key = 'end'; Q = $null } }
    $key = [string]$w.Presentation.Name + '|' + [string]$slide.SlideID
    if ($script:S.CacheKey -ne $key) { $script:S.CacheQ = Read-Question $slide $key; $script:S.CacheKey = $key }
    return @{ Show = $true; Key = $key; Q = $script:S.CacheQ }
  }
  catch { $none.Why = $_.Exception.Message; return $none }   # often just PowerPoint being busy; the next tick tries again
  finally { if ([Runtime.InteropServices.Marshal]::IsComObject($app)) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } }
}

# ---------- quiz server ----------
function Send-Req([string]$kind, [hashtable]$body, $ctx) {
  $body.pin = $script:S.Pin
  $json = ConvertTo-Json $body -Compress -Depth 5
  $content = New-Object System.Net.Http.StringContent($json, [Text.Encoding]::UTF8, 'text/plain')
  $script:S.Job = @{ Kind = $kind; Ctx = $ctx; Task = $script:Http.PostAsync($script:Url, $content) }
}

function Set-Open($q, [datetime]$until) {
  $S = $script:S
  $S.Asked[$q.Key] = $true; $S.OpenKey = $q.Key; $S.Until = $until
  $S.Msg = $q.Label + ' – ಆಯ್ಕೆಗಳು ತೆರೆದಿವೆ'
}

function Complete-Job {
  $S = $script:S; $job = $S.Job
  if (-not $job -or -not $job.Task.IsCompleted) { return }
  $S.Job = $null
  try {
    $resp = $job.Task.GetAwaiter().GetResult()
    $r = ConvertFrom-Json ($resp.Content.ReadAsStringAsync().GetAwaiter().GetResult())
    if ($r -isnot [pscustomobject]) { throw 'bad reply' }
  }
  catch {
    $S.Err = 'ಸಂಪರ್ಕ ಸಮಸ್ಯೆ, ಮತ್ತೆ ಪ್ರಯತ್ನಿಸುತ್ತಿದೆ…'
    $S.RetryAt = [datetime]::Now.AddSeconds(2)
    # The request may have arrived even though the reply was lost: look before asking again.
    if ($job.Kind -eq 'ask') { $S.Check = $job.Ctx }
    return
  }
  if ($r.error -eq 'pin') { $S.On = $false; $S.NeedPin = $true; $S.Err = 'PIN ತಪ್ಪು'; return }
  if ($r.error) { $S.Err = 'ದೋಷ: ' + $r.error; $S.RetryAt = [datetime]::Now.AddSeconds(3); return }
  $S.Err = ''
  switch ($job.Kind) {
    'ask' { Set-Open $job.Ctx ([datetime]::Now.AddSeconds($S.Secs)); $S.Count = 0 }
    'close' { $S.OpenKey = ''; $S.Msg = 'ಸಮಯ ಮುಗಿಯಿತು – ಉತ್ತರ ತೋರಿಸಲಾಗಿದೆ' }
    'new' { $S.Asked = @{}; $S.OpenKey = ''; $S.Count = 0; $S.On = $true; $S.Msg = 'ಹೊಸ ರಸಪ್ರಶ್ನೆ ಸಿದ್ಧ. ಸ್ಲೈಡ್ ಶೋ ಆರಂಭಿಸಿ.' }
    'host' {
      if ($null -ne $r.count) { $S.Count = [int]$r.count }
      if ($S.Check) {
        $q = $S.Check; $S.Check = $null; $f = $r.full
        if ($f -and $f.status -eq 'open' -and ([string]$f.q).Trim() -eq $q.Q) {
          Set-Open $q ([DateTimeOffset]::FromUnixTimeMilliseconds([long]$f.until).LocalDateTime)
        }
      }
    }
  }
}

function Step-Quiz {
  $S = $script:S; $now = [datetime]::Now
  Complete-Job
  $c = Get-Current
  if ($c.Key -ne $S.SeenKey) { $S.SeenKey = $c.Key; $S.SeenAt = $now }
  $S.Slide = if ($c.Why) { 'PowerPoint: ' + $c.Why } elseif (-not $c.Show) { 'ಸ್ಲೈಡ್ ಶೋ ಇನ್ನೂ ಆರಂಭವಾಗಿಲ್ಲ' } elseif ($c.Q) { 'ಸ್ಲೈಡ್: ' + $c.Q.Label } else { 'ಸ್ಲೈಡ್: ಪ್ರಶ್ನೆ ಇಲ್ಲದ ಸ್ಲೈಡ್' }
  if ($S.Job -or -not $S.On -or $now -lt $S.RetryAt) { return }
  if ($S.Check) { Send-Req 'host' @{ a = 'host' } $null; return }
  $steady = ($now - $S.SeenAt).TotalMilliseconds -ge 700      # do not open slides that are only passed over
  if ($S.OpenKey) {
    if ($now -ge $S.Until -or ($steady -and $c.Show -and $c.Key -ne $S.OpenKey)) { Send-Req 'close' @{ a = 'close' } $null; return }
  }
  elseif ($steady -and $c.Q -and -not $S.Asked.ContainsKey($c.Key)) {
    $S.Msg = $c.Q.Label + ' ತೆರೆಯುತ್ತಿದೆ…'
    Send-Req 'ask' @{ a = 'ask'; q = $c.Q.Q; o = $c.Q.O; ans = $c.Q.Ans; secs = $S.Secs } $c.Q; return
  }
  if ($now -ge $S.HostAt) { $S.HostAt = $now.AddSeconds(5); Send-Req 'host' @{ a = 'host' } $null }
}

# ---------- PIN, encrypted by Windows for this user only ----------
function Get-SavedPin {
  try {
    $sec = ConvertTo-SecureString ((Get-Content -LiteralPath $script:PinFile -Raw).Trim())
    return (New-Object System.Net.NetworkCredential('', $sec)).Password
  } catch { return '' }
}
function Save-Pin([string]$pin) {
  [void](New-Item -ItemType Directory -Force (Split-Path $script:PinFile))
  ConvertTo-SecureString $pin -AsPlainText -Force | ConvertFrom-SecureString | Set-Content -LiteralPath $script:PinFile
}

# ---------- window ----------
function New-Ui {
  $bg = [Drawing.ColorTranslator]::FromHtml('#0b1630'); $gold = [Drawing.ColorTranslator]::FromHtml('#e6b84f')
  $f = New-Object Windows.Forms.Form
  $f.Text = 'ಅಚಲನ್ – PPT ಲೈವ್ ಲಿಂಕ್'; $f.ClientSize = '520,330'; $f.StartPosition = 'CenterScreen'
  $f.FormBorderStyle = 'FixedSingle'; $f.MaximizeBox = $false; $f.BackColor = $bg; $f.ForeColor = 'White'
  $f.Font = New-Object Drawing.Font('Nirmala UI', 12)
  $ui = @{ Form = $f }
  $add = { param($n, $type, $text, $x, $y, $w, $h)
    $c = New-Object "Windows.Forms.$type"; $c.Text = $text; $c.SetBounds($x, $y, $w, $h)
    if ($type -eq 'Button') { $c.BackColor = $gold; $c.ForeColor = $bg; $c.FlatStyle = 'Flat' }
    $f.Controls.Add($c); $ui[$n] = $c }
  & $add 'Msg' 'Label' '' 16 12 488 64
  $ui.Msg.Font = New-Object Drawing.Font('Nirmala UI', 15, [Drawing.FontStyle]::Bold); $ui.Msg.ForeColor = $gold
  & $add 'Slide' 'Label' '' 16 80 488 30
  & $add 'Info' 'Label' '' 16 112 488 30
  & $add 'Err' 'Label' '' 16 144 488 30
  $ui.Err.ForeColor = [Drawing.ColorTranslator]::FromHtml('#ff8a8f')
  & $add 'PinL' 'Label' 'PIN' 16 186 60 30
  & $add 'Pin' 'TextBox' '' 80 184 180 32
  $ui.Pin.UseSystemPasswordChar = $true
  & $add 'Go' 'Button' 'ಸಂಪರ್ಕಿಸಿ' 275 180 229 40
  & $add 'SecL' 'Label' 'ಸಮಯ (ಸೆಕೆಂಡ್)' 16 236 170 30
  & $add 'Secs' 'ComboBox' '' 190 234 70 32
  $ui.Secs.DropDownStyle = 'DropDownList'; [void]$ui.Secs.Items.AddRange(@('20', '30', '45', '60')); $ui.Secs.SelectedItem = '60'
  & $add 'New' 'Button' 'ಹೊಸ ರಸಪ್ರಶ್ನೆ' 16 278 240 40
  & $add 'Stop' 'Button' 'ಈಗಲೇ ಉತ್ತರ ತೋರಿಸಿ' 264 278 240 40
  return $ui
}

function Update-Ui($ui) {
  $S = $script:S
  $ui.Msg.Text = $S.Msg; $ui.Slide.Text = $S.Slide; $ui.Err.Text = $S.Err
  $ui.Info.Text = if ($S.OpenKey) { 'ಉಳಿದ ಸಮಯ: ' + [Math]::Max(0, [int]($S.Until - [datetime]::Now).TotalSeconds) + ' ಸೆ   •   ಉತ್ತರಿಸಿದವರು: ' + $S.Count } else { '' }
  foreach ($n in 'PinL', 'Pin', 'Go') { $ui[$n].Visible = -not $S.On }
  $ui.Go.Enabled = -not $S.Job
  $ui.New.Enabled = $S.On -and -not $S.Job; $ui.Stop.Enabled = [bool]$S.OpenKey
}

function Start-App {
  $ui = New-Ui; $S = $script:S
  $S.Msg = 'PIN ನಮೂದಿಸಿ ಸಂಪರ್ಕಿಸಿ'
  $ui.Pin.Text = Get-SavedPin
  $script:Login = $false
  $ask = {
    $a = [Windows.Forms.MessageBox]::Show($ui.Form, "ಹೊಸ ರಸಪ್ರಶ್ನೆ ಆರಂಭಿಸಬೇಕೇ?`n`nYes: ಲೀಡರ್‌ಬೋರ್ಡ್ ಶೂನ್ಯದಿಂದ ಶುರುವಾಗುತ್ತದೆ.`nNo: ಈಗಿನ ಲೀಡರ್‌ಬೋರ್ಡ್ ಮುಂದುವರಿಯುತ್ತದೆ.", 'ಅಚಲನ್', 'YesNo', 'Question')
    return $a -eq 'Yes'
  }
  $ui.Go.Add_Click({
    if (-not $ui.Pin.Text.Trim() -or $S.Job) { return }
    $S.Pin = $ui.Pin.Text.Trim(); $S.Err = ''; $S.NeedPin = $false; $S.Msg = 'ಸಂಪರ್ಕಿಸುತ್ತಿದೆ…'
    $script:Login = $true; Send-Req 'host' @{ a = 'host' } $null
  })
  $ui.Pin.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; $ui.Go.PerformClick() } })
  $ui.Secs.Add_SelectedIndexChanged({ $S.Secs = [int]$ui.Secs.SelectedItem })
  $ui.New.Add_Click({ if (-not $S.Job -and (& $ask)) { Send-Req 'new' @{ a = 'new' } $null } })
  $ui.Stop.Add_Click({ $S.Until = [datetime]::Now })
  $t = New-Object Windows.Forms.Timer; $t.Interval = 300
  $t.Add_Tick({
    $t.Stop()
    try {
      Step-Quiz
      if ($script:Login -and -not $S.Job) {
        $script:Login = $false
        if ($S.Err) { $S.Msg = 'PIN ನಮೂದಿಸಿ ಸಂಪರ್ಕಿಸಿ' }
        else {
          Save-Pin $S.Pin; $S.Msg = 'ಸಿದ್ಧ. ಸ್ಲೈಡ್ ಶೋ ಆರಂಭಿಸಿ.'
          if (& $ask) { Send-Req 'new' @{ a = 'new' } $null } else { $S.On = $true }
        }
      }
      Update-Ui $ui
    } catch { $S.Err = $_.Exception.Message; $ui.Err.Text = $S.Err }
    $t.Start()
  })
  $ui.Form.Add_FormClosing({
    if ($S.OpenKey) {   # do not leave a question open on the site
      try { $t.Stop(); Send-Req 'close' @{ a = 'close' } $null; [void]$S.Job.Task.Wait(8000) } catch { }
    }
  })
  Update-Ui $ui; $t.Start()
  if ($ui.Pin.Text) { $ui.Form.Add_Shown({ $ui.Go.PerformClick() }) }
  [void]$ui.Form.ShowDialog()
}

if (-not $env:ACHALAN_LIB) {
  try { Start-App } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message, 'ಅಚಲನ್') }
}
