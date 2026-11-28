param([string]$Work, [string]$Shots)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class W { [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y); [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll")] public static extern void keybd_event(byte k, byte s, int f, int e); [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint f);
 [DllImport("user32.dll")] public static extern void mouse_event(int f, int dx, int dy, int d, int e); }
'@
[void][W]::SetProcessDPIAware()
$repo = Split-Path $PSScriptRoot -Parent
$exe = Join-Path $repo 'src\PowerPresentations.App\bin\Debug\net10.0-windows\PowerPresentations.App.exe'
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]
function Find($root, $name) { $c = New-Object System.Windows.Automation.PropertyCondition ($AE::NameProperty), $name; $root.FindFirst($TS::Descendants, $c) }
function Front($h) { if ([W]::GetForegroundWindow() -eq $h) { return }; for ($i = 0; $i -lt 6; $i++) { [void][W]::SetWindowPos($h, [IntPtr]::new(-1), 0, 0, 0, 0, 0x43); [W]::keybd_event(0x12, 0, 0, 0); [W]::keybd_event(0x12, 0, 2, 0); [void][W]::SetForegroundWindow($h); Start-Sleep -Milliseconds 300; if ([W]::GetForegroundWindow() -eq $h) { return } } }
function Click($e) { $r = $e.Current.BoundingRectangle; [void][W]::SetCursorPos([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2)); Start-Sleep -Milliseconds 250; [W]::mouse_event(2, 0, 0, 0, 0); [W]::mouse_event(4, 0, 0, 0, 0); Start-Sleep -Milliseconds 600 }
function Press($root, $name) {
    $e = $null; for ($t = 0; $t -lt 10 -and -not $e; $t++) { $e = Find $root $name; if (-not $e) { Start-Sleep -Milliseconds 300 } }
    if (-not $e) { throw "controllo non trovato: $name" }
    $o = $null
    if ($e.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$o)) { $o.Invoke() }
    elseif ($e.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$o)) { $o.Select() }
    elseif ($e.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$o)) { Front $script:h; Click $e }
    else { throw "nessun pattern per $name" }
    Start-Sleep -Milliseconds 700
}
function Status { $r = $script:root.FindAll($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition ($AE::ControlTypeProperty), ([System.Windows.Automation.ControlType]::Text))); foreach ($x in $r) { if ($x.Current.Name -like 'Diapositiva * di *' -or $x.Current.Name -like 'Forma *' -or $x.Current.Name -like '*copiat*' -or $x.Current.Name -like '*sostituzion*') { return $x.Current.Name } }; return '' }
function InDialog($name, $timeout = 8) {
    $end = (Get-Date).AddSeconds($timeout)
    while ((Get-Date) -lt $end) {
        foreach ($w in $AE::RootElement.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) { if ($w.Current.ProcessId -eq $script:p.Id) { $e = Find $w $name; if ($e) { return @($w, $e) } } }
        Start-Sleep -Milliseconds 300
    }
    throw "finestra/controllo non trovato: $name"
}
function FindEdit($root, $name) { $c = New-Object System.Windows.Automation.AndCondition((New-Object System.Windows.Automation.PropertyCondition ($AE::NameProperty), $name), (New-Object System.Windows.Automation.PropertyCondition ($AE::ControlTypeProperty), ([System.Windows.Automation.ControlType]::Edit))); $root.FindFirst($TS::Descendants, $c) }
function SetText($e, $v) { $o = $e.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern); $o.SetValue($v) }
function Keys($k) { Front $script:h; [System.Windows.Forms.SendKeys]::SendWait($k); Start-Sleep -Milliseconds 900 }
function Keys($k) { Front $script:h; [System.Windows.Forms.SendKeys]::SendWait($k); Start-Sleep -Milliseconds 700 }
function Shot($name) { $r = $script:root.Current.BoundingRectangle; $bmp = New-Object System.Drawing.Bitmap ([int]$r.Width), ([int]$r.Height); $g = [System.Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen([int]$r.X, [int]$r.Y, 0, 0, $bmp.Size); $bmp.Save((Join-Path $Shots ($name + '.png'))); $g.Dispose(); $bmp.Dispose() }
function StatusText { $r = $script:root.FindAll($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition ($AE::ControlTypeProperty), ([System.Windows.Automation.ControlType]::Text))); foreach ($t in $r) { $n = $t.Current.Name; if ($n -like 'Diapositiva * di *' -or $n -like 'Non si pu*' -or $n -like 'La presentazione non ha*' -or $n -like 'Seleziona prima*') { return $n } }; return '' }
function Pt($lay, $x, $y) {   # punto slide (pt) -> schermo, con la stessa formula di SlideView.Layout_
    $v = Find $script:root 'Area di lavoro'; if (-not $v) { $v = $script:root.FindFirst($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition ($AE::ClassNameProperty), 'SlideView')) }
    $r = $v.Current.BoundingRectangle; $k = [Math]::Min(($r.Width - 56) / $lay.w, ($r.Height - 56) / $lay.h)
    $ox = $r.X + ($r.Width - $lay.w * $k) / 2; $oy = $r.Y + ($r.Height - $lay.h * $k) / 2
    return @{ X = [int]($ox + $x * $k); Y = [int]($oy + $y * $k); K = $k }
}
function MouseAt($p) { Front $script:h; [void][W]::SetCursorPos($p.X, $p.Y); Start-Sleep -Milliseconds 200 }
function ClickAt($p, [int]$n = 1) { MouseAt $p; for ($i = 0; $i -lt $n; $i++) { [W]::mouse_event(2, 0, 0, 0, 0); [W]::mouse_event(4, 0, 0, 0, 0); Start-Sleep -Milliseconds 80 }; Start-Sleep -Milliseconds 500 }
function DragTo($a, $b) { MouseAt $a; [W]::mouse_event(2, 0, 0, 0, 0); Start-Sleep -Milliseconds 150; foreach ($s in 1..8) { [void][W]::SetCursorPos([int]($a.X + ($b.X - $a.X) * $s / 8), [int]($a.Y + ($b.Y - $a.Y) * $s / 8)); Start-Sleep -Milliseconds 40 }; [W]::mouse_event(4, 0, 0, 0, 0); Start-Sleep -Milliseconds 600 }
function Zip($file, $entry) { Add-Type -AssemblyName System.IO.Compression.FileSystem; $z = [IO.Compression.ZipFile]::OpenRead($file); try { $e = $z.GetEntry($entry); $sr = New-Object IO.StreamReader $e.Open(); $sr.ReadToEnd() } finally { $z.Dispose() } }
# x dell'off del primo <p:grpSp> (non quello del gruppo radice <p:spTree>, che e' sempre 0)
function GrpOff($xml) { if ($xml -match '(?s)<p:grpSp[ >].*?<p:grpSpPr><a:xfrm><a:off x="(\d+)"') { [long]$Matches[1] } else { throw 'gruppo senza xfrm' } }
function Start-App($file) {
    $script:p = Start-Process $exe -ArgumentList "`"$file`"" -PassThru
    $deadline = (Get-Date).AddSeconds(25); while (-not $p.MainWindowHandle -or $p.MainWindowHandle -eq 0) { Start-Sleep -Milliseconds 300; $p.Refresh(); if ((Get-Date) -gt $deadline) { throw 'finestra non apparsa' } }
    Start-Sleep -Seconds 2; $script:h = $p.MainWindowHandle; Front $script:h; $script:root = $AE::FromHandle($script:h)
}
function Stop-App { if ($script:p -and -not $script:p.HasExited) { Stop-Process -Id $script:p.Id -Force } }
function PressBtn($name) { $e = Find $script:root $name; if (-not $e) { throw "controllo non trovato: $name" }; $o = $null; if ($e.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$o)) { $o.Invoke() } elseif ($e.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$o)) { $o.Select() } else { Front $script:h; Click $e }; Start-Sleep -Milliseconds 600 }
New-Item -ItemType Directory -Force $Shots | Out-Null
$lay = Get-Content (Join-Path $Work 'layout.json') -Raw | ConvertFrom-Json
$res = [ordered]@{}
try {
    # --- A: file senza diapositive
    Start-App (Join-Path $Work 'nosl.pptx')
    PressBtn 'Inserisci'; $res.noSlIcone = [bool](Find $root 'Icone'); PressBtn 'Presentazione'; $res.noSlRegistra = [bool](Find $root 'Registra')
    PressBtn 'Home'; PressBtn 'Elimina forma'; $res.noSlStatusRibbon = StatusText
    Keys '^a'; Keys '^c'; Keys '^v'; Keys '{DEL}'; Keys '{F5}'; $res.noSlStatusF5 = StatusText
    $res.noSlAlive = -not $p.HasExited; Shot 'A-senza-slide'; Stop-App
    # --- B: forma ruotata, linea sottile, testo con a capo morbido, Annulla
    $f = Join-Path $Work 's1.pptx'; Start-App $f
    $pa = Pt $lay $lay.rotAlong.x $lay.rotAlong.y; ClickAt $pa; $res.rotAlong = StatusText
    $pb = Pt $lay $lay.rotAcross.x $lay.rotAcross.y; ClickAt (Pt $lay 20 20); ClickAt $pb; $res.rotAcross = StatusText
    $pl = Pt $lay ($lay.line.x + 50) ($lay.line.y + 2); ClickAt $pl; $res.line = StatusText
    $ph = Pt $lay ($lay.line.x + $lay.line.w) $lay.line.y; $pt = @{ X = $ph.X + 60; Y = $ph.Y }; DragTo $ph $pt; Shot 'B-linea-trascinata'; Keys '^s'
    $res.lineXml = (Zip $f 'ppt/slides/slide1.xml') -match 'cy="0"'
    ClickAt (Pt $lay 20 20); $tb = Pt $lay ($lay.text.x + 20) ($lay.text.y + $lay.text.h / 2); ClickAt $tb 2
    Keys '^{END}'; Keys 'Z'; Keys '^{ENTER}'; Keys '^s'; $xml = Zip $f 'ppt/slides/slide1.xml'
    $res.textBr = ($xml -match '<a:br') -and ($xml -notmatch [char]0x0B) -and ($xml -match 'Z')
    $res.textVal = ([regex]::Matches($xml, '<a:t>(riga due[^<]*)</a:t>') | ForEach-Object { $_.Groups[1].Value }) -join '|'
    $before = ([regex]::Matches($xml, '<p:sp[ >]')).Count
    PressBtn 'Inserisci'; PressBtn 'Casella di testo'; Keys '{ESC}'; PressBtn 'Tabella'; Keys '^s'; $mid = Zip $f 'ppt/slides/slide1.xml'
    Keys '^z'; Keys '^z'; Keys '^s'; $after = Zip $f 'ppt/slides/slide1.xml'
    $res.insertUndo = (([regex]::Matches($mid, '<p:sp[ >]')).Count -gt $before) -and (([regex]::Matches($after, '<p:sp[ >]')).Count -eq $before) -and ($after -notmatch '<a:tbl>')
    Shot 'B-dopo-annulla'; Stop-App
    # --- C: gruppo
    $lay.w = $lay.gw; $lay.h = $lay.gh; $f = Join-Path $Work 'g.pptx'; Start-App $f
    $pg = Pt $lay $lay.group.cx $lay.group.cy; ClickAt $pg; $res.groupSel = StatusText
    $gx = GrpOff (Zip $f 'ppt/slides/slide1.xml')
    DragTo $pg @{ X = $pg.X + 50; Y = $pg.Y + 30 }; Keys '^s'
    $gx2 = GrpOff (Zip $f 'ppt/slides/slide1.xml')
    $res.groupMoved = ([long]$gx2 -gt [long]$gx); $res.groupXs = "$gx -> $gx2"; $res.groupDx = ($gx2 - $gx) / 12700.0; $res.groupDxExp = 50 / $pg.K
    PressBtn 'Home'; PressBtn 'Grassetto'; PressBtn 'Corsivo'; PressBtn 'Sottolineato'; PressBtn 'Aumenta dimensione carattere'; PressBtn 'Colore carattere rosso'; Keys '^s'
    $x = Zip $f 'ppt/slides/slide1.xml'; $res.groupSz = [int](([regex]::Matches($x, 'sz="(\d+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -First 1)); $res.groupFmt = ($x -match 'b="1"') -and ($x -match 'i="1"') -and ($x -match 'u="sng"') -and ($x -match 'C00000')
    Shot 'C-gruppo'; Stop-App
} catch { $res.error = $_.Exception.Message + ' @' + $_.InvocationInfo.ScriptLineNumber } finally { Stop-App }
$res | ConvertTo-Json -Compress
