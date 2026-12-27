param($f,$o)
$had = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count
$a = New-Object -ComObject PowerPoint.Application
$p = $a.Presentations.Open($f, -1, 0, 0)
if (-not (Test-Path $o)) { New-Item -ItemType Directory $o | Out-Null }
$p.Export($o, 'PNG', 1280, 720); $n = $p.Slides.Count; $p.Close()
if ($had -eq 0 -and $a.Presentations.Count -eq 0) { $a.Quit() }
"slides $n, PowerPoint was running: $had"
