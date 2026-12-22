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
[Windows.Forms.SendKeys]::SendWait('{ENTER}'); Start-Sleep 3; Shot '2-ready'
Go 1 2500                 # title slide: nothing
Go 2 9000; Shot '3-open'  # Q1: first reply is lost, must not be asked twice
Go 3 200; Go 4 6000       # Q2 only passed over; Q3 opens and Q1 closes
Go 2 4000                 # back to Q1: Q3 closes, Q1 is not asked again
Go 3 24000                # Q2 opens and closes by itself after 20 s
Go 5 3000; Shot '4-end'
$L = @(Get-Content $log -Encoding UTF8 | Where-Object { $_ } | ForEach-Object { $_ | ConvertFrom-Json })
Get-Content $log -Encoding UTF8
$got = ($L | ForEach-Object { if ($_.a -eq 'ask') { "ask$($_.ans)" } else { $_.a } }) -join ' '
"got: $got"
if ($got -ne 'new ask2 close ask4 close ask3 close') { throw 'wrong sequence' }
if ($L[1].q -ne ([regex]::Unescape('\u0C95\u0CA8\u0CCD\u0CA8\u0CA1') + " Q1:`ni. one`nii. two")) { throw 'wrong question text' }
if ($L[1].o[1] -ne ([string][char]0x0C86 + " '1'")) { throw 'wrong option text' }
$gap = $L[6].t - $L[5].t; if ($gap -lt 19 -or $gap -gt 24) { throw "auto close after $gap s" }
'PASS'
