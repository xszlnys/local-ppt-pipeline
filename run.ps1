param(
  [string]$Topic = "",
  [string]$Brief = "",
  [string]$Edits = "",
  [switch]$NoRewrite,
  [switch]$NoImages,
  [switch]$NoVision,
  [switch]$NoEdit,
  [int]$Slides = 0,
  [string]$Template = "",
  [string]$Python = ""
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$script = Join-Path $here 'pipeline.py'

# Interpreter resolution order: -Python, $env:PPT_PIPELINE_PYTHON, python, py -3.
$pyExe = $Python
if (-not $pyExe) { $pyExe = $env:PPT_PIPELINE_PYTHON }
$prefix = @()
if (-not $pyExe) {
  $cmd = Get-Command python -ErrorAction SilentlyContinue
  if ($cmd) {
    $pyExe = $cmd.Source
  } else {
    $py = Get-Command py -ErrorAction SilentlyContinue
    if ($py) {
      $pyExe = $py.Source
      $prefix = @('-3')
    }
  }
}
if (-not $pyExe) {
  Write-Error "找不到 Python。请安装 Python 3.10+ 并安装依赖（python-pptx、Pillow），或用 -Python 指定解释器路径。"
  exit 1
}

$a = @()
$a += $prefix
$a += $script
if ($Topic)    { $a += @('--topic', $Topic) }
if ($Brief)    { $a += @('--brief', $Brief) }
if ($Edits)    { $a += @('--edits', $Edits) }
if ($NoRewrite){ $a += '--no-rewrite' }
if ($NoImages) { $a += '--no-images' }
if ($NoVision) { $a += '--no-vision' }
if ($NoEdit)   { $a += '--no-edit' }
if ($Slides -gt 0) { $a += @('--slides', "$Slides") }
if ($Template) { $a += @('--template', $Template) }

& $pyExe @a
exit $LASTEXITCODE
