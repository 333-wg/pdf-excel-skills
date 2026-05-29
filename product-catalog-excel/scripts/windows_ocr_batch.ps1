param(
  [Parameter(Mandatory=$true)][string]$ImagesDir,
  [string]$OutputPath,
  [string]$Pattern = 'page_*.png',
  [string]$Language = 'zh-Hans-CN'
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ocrScript = Join-Path $scriptDir 'windows_ocr.ps1'
$resolvedImagesDir = [System.IO.Path]::GetFullPath($ImagesDir)
if (-not [System.IO.Directory]::Exists($resolvedImagesDir)) {
  throw "Images directory not found: $resolvedImagesDir"
}

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
  $OutputPath = Join-Path $resolvedImagesDir 'ocr_pages.txt'
}
$resolvedOutputPath = [System.IO.Path]::GetFullPath($OutputPath)
$outputDir = Split-Path -Parent $resolvedOutputPath
if (-not [System.IO.Directory]::Exists($outputDir)) {
  New-Item -ItemType Directory -Force -Path $outputDir | Out-Null
}

$files = Get-ChildItem -Path $resolvedImagesDir -File -Filter $Pattern | Sort-Object Name
if ($files.Count -eq 0) {
  throw "No image files matched pattern '$Pattern' in $resolvedImagesDir"
}

$utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$writer = [System.IO.StreamWriter]::new($resolvedOutputPath, $false, $utf8NoBom)
try {
  foreach ($file in $files) {
    $title = "===== $($file.BaseName) ====="
    [Console]::Out.WriteLine($title)
    $writer.WriteLine($title)

    $text = & powershell -NoProfile -ExecutionPolicy Bypass -File $ocrScript -ImagePath $file.FullName -Language $Language
    if ($LASTEXITCODE -ne 0) {
      throw "OCR failed for: $($file.FullName)"
    }
    $writer.WriteLine($text)
    $writer.WriteLine()
  }
}
finally {
  $writer.Dispose()
}

[Console]::Out.WriteLine($resolvedOutputPath)