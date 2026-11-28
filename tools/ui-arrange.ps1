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
function CtrlClickAt($p) { Front $script:h; [W]::keybd_event(0x11, 0, 0, 0); ClickAt $p; [W]::keybd_event(0x11, 0, 2, 0); Start-Sleep -Milliseconds 300 }
function ShapeX($xml, $id) { if ($xml -match "(?s)<p:cNvPr id=`"$id`".*?<a:off x=`"(\d+)`"") { [long]$Matches[1] } else { -1 } }
function Ids($xml) { @([regex]::Matches($xml, '<p:cNvPr id="(\d+)"') | ForEach-Object { [int]$_.Groups[1].Value }) }
New-Item -ItemType Directory -Force $Shots | Out-Null
$lay = Get-Content (Join-Path $Work 'layout.json') -Raw | ConvertFrom-Json
$res = [ordered]@{}
try {
    $f = Join-Path $Work 'arr.pptx'; Start-App $f
    $pa = Pt $lay $lay.a.x $lay.a.y; $pb = Pt $lay $lay.b.x $lay.b.y; $pc = Pt $lay $lay.c.x $lay.c.y
    # raggruppa a+b, poi separa
    ClickAt $pa; CtrlClickAt $pb; PressBtn 'Home'; PressBtn 'Raggruppa'; Keys '^s'; $x = Zip $f 'ppt/slides/slide1.xml'
    $res.grouped = $x -match '<p:grpSp[ >]'; $res.groupSel = StatusText
    PressBtn 'Separa'; Keys '^s'; $x = Zip $f 'ppt/slides/slide1.xml'; $res.ungrouped = $x -notmatch '<p:grpSp[ >]'; $res.idsAfterUngroup = (Ids $x) -join ','
    # ordine: a in primo piano, poi in secondo piano
    ClickAt (Pt $lay 20 20); ClickAt $pa; PressBtn 'Porta in primo piano'; Keys '^s'; $ids = Ids (Zip $f 'ppt/slides/slide1.xml'); $res.frontLast = $ids[-1] -eq $lay.aId
    PressBtn 'Porta in secondo piano'; Keys '^s'; $ids = Ids (Zip $f 'ppt/slides/slide1.xml'); $res.backIndex = [array]::IndexOf($ids, [int]$lay.aId); $res.backFirst = ($ids | Where-Object { $_ -gt 1 })[0] -eq $lay.aId
    # allinea a sinistra a,b,c
    ClickAt (Pt $lay 20 20); ClickAt $pa; CtrlClickAt $pb; CtrlClickAt $pc; PressBtn 'Allinea forme'
    $d = InDialog 'Allinea a sinistra'; $o = $null; if ($d[1].TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$o)) { $o.Select() }; Start-Sleep -Milliseconds 300; [System.Windows.Forms.SendKeys]::SendWait('{ENTER}'); Start-Sleep -Milliseconds 800
    Keys '^s'; $x = Zip $f 'ppt/slides/slide1.xml'; $res.leftXs = (@($lay.aId, $lay.bId, $lay.cId) | ForEach-Object { ShapeX $x $_ }) -join ','
    Shot 'arrange-fine'; Stop-App
    # entra nel gruppo con doppio clic, sposta il figlio g1 (id 2), Esc esce
    $lay.w = $lay.gw; $lay.h = $lay.gh; $f = Join-Path $Work 'grp.pptx'; Start-App $f
    $p1 = Pt $lay $lay.g1.x $lay.g1.y; $x0 = Zip $f 'ppt/slides/slide1.xml'; $res.kidX0 = ShapeX $x0 2; $res.kid2X0 = ShapeX $x0 3
    ClickAt $p1; ClickAt $p1 2; $res.enterSel = StatusText
    DragTo $p1 @{ X = $p1.X + 40; Y = $p1.Y }; Keys '{ESC}'; $res.exitSel = StatusText; Keys '^s'; $x1 = Zip $f 'ppt/slides/slide1.xml'
    $res.kidX1 = ShapeX $x1 2; $res.kid2X1 = ShapeX $x1 3; $res.kidDx = ($res.kidX1 - $res.kidX0) / 12700.0; $res.kidDxExp = 40 / $p1.K
    Shot 'arrange-gruppo'; Stop-App
} catch { $res.error = $_.Exception.Message + ' @' + $_.InvocationInfo.ScriptLineNumber } finally { Stop-App }
$res | ConvertTo-Json -Compress
