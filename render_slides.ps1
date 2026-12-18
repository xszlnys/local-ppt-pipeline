param(
  [Parameter(Mandatory=$true)][string]$Pptx,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [int]$Width = 1280,
  [int]$Height = 720
)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Get-ChildItem -LiteralPath $OutDir -Filter 'slide_*.png' -ErrorAction SilentlyContinue | Remove-Item -Force
$ppt = $null
try {
  $ppt = New-Object -ComObject PowerPoint.Application
  $ppt.DisplayAlerts = 1
  $pres = $ppt.Presentations.Open($Pptx, $true, $false, $false)
  try {
    $i = 1
    foreach ($slide in $pres.Slides) {
      $out = Join-Path $OutDir ("slide_{0:D2}.png" -f $i)
      $slide.Export($out, 'PNG', $Width, $Height)
      $i++
    }
  } finally {
    $pres.Close()
  }
} finally {
  if ($ppt) {
    try { $ppt.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null } catch {}
  }
}
