param($f,$o)
# Exports every slide as PNG and lists text that is higher than its box (it will run into the next object)
$had = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count
$a = New-Object -ComObject PowerPoint.Application
$p = $a.Presentations.Open($f, -1, 0, 0)
if (-not (Test-Path $o)) { New-Item -ItemType Directory $o | Out-Null }
$p.Export($o, 'PNG', 1280, 720); $n = $p.Slides.Count
foreach ($s in $p.Slides) { foreach ($q in $s.Shapes) { try {
  if ($q.HasTextFrame -and $q.TextFrame.HasText -and $q.Name -notlike 'Equation*') {
    $need = $q.TextFrame.TextRange.BoundHeight; if ($need -gt $q.Height + 5) { $t = $q.TextFrame.TextRange.Text; "slide $($s.SlideIndex): text needs $([int]$need) pt, box has $([int]$q.Height) pt: " + $t.Substring(0, [Math]::Min(45, $t.Length)) } } } catch {} } }
$p.Close()
if ($had -eq 0 -and $a.Presentations.Count -eq 0) { $a.Quit() }
"slides $n, PowerPoint was running: $had"
