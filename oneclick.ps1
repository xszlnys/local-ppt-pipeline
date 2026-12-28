$ErrorActionPreference = 'SilentlyContinue'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$py = $env:PPT_PIPELINE_PYTHON
if (-not $py) {
  $cmd = Get-Command python -ErrorAction SilentlyContinue
  if ($cmd) { $py = $cmd.Source } else { $py = 'python' }
}
$url = 'http://127.0.0.1:8787/'

function Test-Up {
  try {
    $r = Invoke-WebRequest -Uri ($url + 'api/ping') -UseBasicParsing -TimeoutSec 2
    return $true
  } catch { return $false }
}

if (-not (Test-Up)) {
  Start-Process -FilePath $py -ArgumentList @((Join-Path $root 'oneclick_server.py')) -WorkingDirectory $root -WindowStyle Hidden
  for ($i = 0; $i -lt 40; $i++) {
    Start-Sleep -Milliseconds 300
    if (Test-Up) { break }
  }
}

if (Test-Up) {
  $edge = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
  if (Test-Path -LiteralPath $edge) {
    Start-Process -FilePath $edge -ArgumentList @('--new-window', $url)
  } else {
    Start-Process $url
  }
} else {
  Add-Type -AssemblyName System.Windows.Forms
  [System.Windows.Forms.MessageBox]::Show('PPT service did not start. Ask Yu to take a look.', 'PPT') | Out-Null
}
