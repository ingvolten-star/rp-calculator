$AppDir = $PSScriptRoot
$PythonExe = "C:\Users\Admin\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$Port = 8765

if (-not (Test-Path -LiteralPath $PythonExe)) {
  Write-Host "Python runtime was not found:"
  Write-Host $PythonExe
  Read-Host "Press Enter to close"
  exit 1
}

while ($Port -lt 8790) {
  $busy = Get-NetTCPConnection -LocalAddress 127.0.0.1 -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
  if (-not $busy) { break }
  $Port++
}

if ($Port -ge 8790) {
  Write-Host "No free local port was found between 8765 and 8789."
  Read-Host "Press Enter to close"
  exit 1
}

$Arguments = "-m http.server $Port --bind 127.0.0.1 --directory `"$AppDir`""
Start-Process -FilePath $PythonExe -ArgumentList $Arguments -WindowStyle Minimized
Start-Sleep -Seconds 2
Start-Process "http://127.0.0.1:$Port/"
Write-Host "App opened: http://127.0.0.1:$Port/"
Read-Host "Press Enter to close"
