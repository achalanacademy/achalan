# End-to-end test of Achalan-PPT-Live.cmd on Windows PowerShell 5.1 with a fake PowerPoint and quiz server.
$ErrorActionPreference = 'Stop'
$here = Split-Path $MyInvocation.MyCommand.Path; $out = Join-Path $here 'out'; [void](New-Item -ItemType Directory -Force $out)
$slide = "$out\slide.txt"; $log = "$out\log.txt"; Set-Content $slide 0; Set-Content $log '' -NoNewline
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
function Shot($n) { $b = [Windows.Forms.Screen]::PrimaryScreen.Bounds; $m = New-Object Drawing.Bitmap $b.Width, $b.Height
  [Drawing.Graphics]::FromImage($m).CopyFromScreen(0, 0, 0, 0, $m.Size); $j = New-Object Drawing.Bitmap $m, 768, 576; $j.Save("$out\$n.jpg", 'Jpeg')
  "IMG $n " + [Convert]::ToBase64String([IO.File]::ReadAllBytes("$out\$n.jpg")) }
function Go($n, $wait) { Set-Content $slide $n; Start-Sleep -Milliseconds $wait }
Start-Process python -ArgumentList "`"$here\mock_server.py`" `"$log`"" -NoNewWindow
Start-Process powershell -ArgumentList "-NoProfile -STA -ExecutionPolicy Bypass -File `"$here\fake_ppt.ps1`" -SlideFile `"$slide`"" -NoNewWindow
Start-Sleep 12
$a = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
"fake slide show windows: $($a.SlideShowWindows.Count)"; 
Set-Content $slide 2; $w = $a.SlideShowWindows.Item(1); "slide $($w.View.Slide.SlideID) of $($w.Presentation.Name), $(@($w.View.Slide.Shapes).Count) shapes"; Set-Content $slide 0
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($a)
# same file, pointed at the local server, in a folder whose name needs quoting
$dir = Join-Path $out "a b's"; [void](New-Item -ItemType Directory -Force $dir)
$t = [IO.File]::ReadAllText("$here\..\Achalan-PPT-Live.cmd") -replace 'https://script\.google\.com/macros/s/[^'']+', 'http://127.0.0.1:8765/' -replace 'Secs = 60', 'Secs = 20' -replace "SelectedItem = '60'", "SelectedItem = '20'"
[IO.File]::WriteAllText("$dir\t.cmd", $t, (New-Object Text.UTF8Encoding $false))
[void](New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\AchalanQuiz")
ConvertTo-SecureString '1234' -AsPlainText -Force | ConvertFrom-SecureString | Set-Content "$env:LOCALAPPDATA\AchalanQuiz\pin.txt"
Start-Process "$dir\t.cmd"
Start-Sleep 12; Shot '1-confirm'
[void](New-Object -ComObject WScript.Shell).AppActivate([regex]::Unescape('\u0C85\u0C9A\u0CB2\u0CA8\u0CCD')); Start-Sleep 1
[Windows.Forms.SendKeys]::SendWait('{ENTER}'); Start-Sleep 3; Shot '2-ready'
Add-Type -Namespace T -Name M -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y); [DllImport("user32.dll")] public static extern void mouse_event(int f, int x, int y, int d, IntPtr e);'
function Click($i) {   # option i on the fake slide: scale 240/960, 10 px bar on top
  $x = [int]((40 + 460 * ($i % 2) + 210) / 4); $y = [int]((300 + 100 * [Math]::Floor($i / 2) + 40) / 4) + 10
  [void][T.M]::SetCursorPos($x, $y); Start-Sleep -Milliseconds 60; [T.M]::mouse_event(2, 0, 0, 0, 0); [T.M]::mouse_event(4, 0, 0, 0, 0) }
Go 1 2500                 # title slide: nothing
Go 2 9000; Shot '3-open'  # Q1: first reply is lost, must not be asked twice
Go 3 200; Go 4 6000       # Q2 only passed over; Q3 opens and Q1 closes
Go 2 4000                 # back to Q1: Q3 closes, Q1 is not asked again
Go 3 24000                # Q2 opens; its 20 s run out and it stays open
Shot '4-over'
Click 0; Start-Sleep 2    # a wrong option does not show the answer
Click 2; Start-Sleep 3    # the right one does
Go 5 3000; Shot '5-end'
# the end-of-class button (its text has the word for "class") asks once, then sends 'end'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type -Namespace T -Name W -MemberDefinition '[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);'
$cond = New-Object Windows.Automation.PropertyCondition ([Windows.Automation.AutomationElement]::ControlTypeProperty), ([Windows.Automation.ControlType]::Button)
$word = [regex]::Unescape('\u0CA4\u0CB0\u0C97\u0CA4\u0CBF')
$btn = $null
foreach ($w in [Windows.Automation.AutomationElement]::RootElement.FindAll('Children', [Windows.Automation.Condition]::TrueCondition)) {
  if (-not $w.Current.Name.StartsWith([regex]::Unescape('\u0C85\u0C9A\u0CB2\u0CA8\u0CCD'))) { continue }
  foreach ($b in $w.FindAll('Descendants', $cond)) { if ($b.Current.Name.Contains($word)) { $btn = $b } } }
if (-not $btn) { throw 'no end button' }
[void][T.W]::PostMessage([IntPtr]$btn.Current.NativeWindowHandle, 0xF5, [IntPtr]::Zero, [IntPtr]::Zero); Start-Sleep 2; Shot '6-ask-end'
[Windows.Forms.SendKeys]::SendWait('{ENTER}'); Start-Sleep 3; Shot '7-ended'
$L = @(Get-Content $log -Encoding UTF8 | Where-Object { $_ } | ForEach-Object { $_ | ConvertFrom-Json })
Get-Content $log -Encoding UTF8
$got = ($L | ForEach-Object { if ($_.a -eq 'ask') { "ask$($_.ans)" } else { $_.a } }) -join ' '
"got: $got"
if ($got -ne 'new ask2 close ask4 close ask3 close end') { throw 'wrong sequence' }
if ($L[1].q -ne ([regex]::Unescape('\u0C95\u0CA8\u0CCD\u0CA8\u0CA1') + " Q1:`ni. one`nii. two")) { throw 'wrong question text' }
if ($L[1].o[1] -ne ([string][char]0x0C86 + " '1'")) { throw 'wrong option text' }
$gap = $L[6].t - $L[5].t; if ($gap -lt 24 -or $gap -gt 28) { throw "answer shown after $gap s" }
'PASS'
