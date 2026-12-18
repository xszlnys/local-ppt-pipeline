param(
  [int]$Interval = 2,
  [double]$TempWarn = 80,
  [int]$FreeMinMB = 1024
)
# Minimal GPU monitor for the 8GB laptop: time, util%, vram used/total, free MB, temp, flags.
$ErrorActionPreference = 'SilentlyContinue'
while ($true) {
  $line = (nvidia-smi --query-gpu=utilization.gpu,memory.used,memory.total,temperature.gpu --format=csv,noheader,nounits) -split ','
  if ($line.Count -ge 4) {
    $u = [int]$line[0].Trim(); $used = [int]$line[1].Trim(); $total = [int]$line[2].Trim(); $temp = [double]$line[3].Trim()
    $free = $total - $used
    $flags = @()
    if ($temp -ge $TempWarn) { $flags += 'TEMP!' }
    if ($free -lt $FreeMinMB) { $flags += 'VRAM!' }
    $color = 'Gray'
    if ($flags.Count -gt 0) { $color = 'Yellow' }
    if ($temp -ge 85 -or $free -lt 512) { $color = 'Red' }
    Write-Host ("{0}  util {1,3}%  vram {2}/{3} MiB (free {4})  temp {5:N1}C  {6}" -f (Get-Date -Format 'HH:mm:ss'), $u, $used, $total, $free, $temp, ($flags -join ' ')) -ForegroundColor $color
  }
  Start-Sleep -Seconds $Interval
}
