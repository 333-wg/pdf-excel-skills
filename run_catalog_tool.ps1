[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet("install-deps", "self-test", "inspect-pdf", "inspect-pdf-quick", "inspect-pdf-final", "inspect-excel", "excel-to-json", "extract-excel-images", "review", "validate", "generate")]
    [string]$Command = "self-test",

    [string]$InputJson,
    [string]$Pdf,
    [string]$Excel,
    [string]$OutDir,
    [string]$Out,
    [string]$SourceName,
    [string]$Prefix = "image",
    [double]$Scale = 1.5,
    [int]$MaxPages = 0,
    [switch]$ExtractImages,
    [switch]$Overwrite,
    [switch]$SkipLayoutCheck,
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$skillRoot = Join-Path $scriptRoot "product-catalog-excel"
$scriptsRoot = Join-Path $skillRoot "scripts"
$depsRoot = Join-Path $scriptRoot ".deps-python"
$requirements = Join-Path $scriptRoot "requirements.txt"

function Resolve-PythonCommand {
    param([string]$PythonCommand)
    return $PythonCommand
}

function Invoke-ToolPython {
    param([string[]]$Arguments)

    $env:PYTHONIOENCODING = "utf-8"
    if (Test-Path -LiteralPath $depsRoot) {
        $existingPath = $env:PYTHONPATH
        if ([string]::IsNullOrWhiteSpace($existingPath)) {
            $env:PYTHONPATH = $depsRoot
        } elseif ($existingPath -notlike "*$depsRoot*") {
            $env:PYTHONPATH = "$depsRoot;$existingPath"
        }
    }

    & (Resolve-PythonCommand $Python) @Arguments
    if ($LASTEXITCODE -ne 0) {
        exit $LASTEXITCODE
    }
}

function Require-PathValue {
    param(
        [string]$Value,
        [string]$Name
    )
    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "Missing required parameter: $Name"
    }
}

switch ($Command) {
    "install-deps" {
        if (-not (Test-Path -LiteralPath $requirements)) {
            throw "requirements.txt not found: $requirements"
        }
        New-Item -ItemType Directory -Path $depsRoot -Force | Out-Null
        Invoke-ToolPython @("-m", "pip", "install", "--target", $depsRoot, "-r", $requirements)
    }

    "self-test" {
        Invoke-ToolPython @(Join-Path $scriptsRoot "self_test.py")
    }

    "inspect-pdf" {
        Require-PathValue $Pdf "-Pdf"
        Require-PathValue $OutDir "-OutDir"
        $args = @(
            (Join-Path $scriptsRoot "inspect_pdf.py"),
            "--pdf", $Pdf,
            "--out-dir", $OutDir,
            "--scale", "$Scale"
        )
        if ($MaxPages -gt 0) {
            $args += @("--max-pages", "$MaxPages")
        }
        if ($ExtractImages) {
            $args += "--extract-images"
        }
        Invoke-ToolPython $args
    }

    "inspect-pdf-quick" {
        Require-PathValue $Pdf "-Pdf"
        Require-PathValue $OutDir "-OutDir"
        $quickScale = if ($PSBoundParameters.ContainsKey("Scale")) { $Scale } else { 1.5 }
        $quickMaxPages = if ($MaxPages -gt 0) { $MaxPages } else { 5 }
        $args = @(
            (Join-Path $scriptsRoot "inspect_pdf.py"),
            "--pdf", $Pdf,
            "--out-dir", $OutDir,
            "--scale", "$quickScale",
            "--max-pages", "$quickMaxPages",
            "--extract-images",
            "--inspection-mode", "quick"
        )
        Invoke-ToolPython $args
    }

    "inspect-pdf-final" {
        Require-PathValue $Pdf "-Pdf"
        Require-PathValue $OutDir "-OutDir"
        $finalScale = if ($PSBoundParameters.ContainsKey("Scale")) { $Scale } else { 3 }
        $args = @(
            (Join-Path $scriptsRoot "inspect_pdf.py"),
            "--pdf", $Pdf,
            "--out-dir", $OutDir,
            "--scale", "$finalScale",
            "--extract-images",
            "--inspection-mode", "final"
        )
        if ($MaxPages -gt 0) {
            $args += @("--max-pages", "$MaxPages")
        }
        Invoke-ToolPython $args
    }

    "review" {
        Require-PathValue $InputJson "-InputJson"
        $args = @(
            (Join-Path $scriptsRoot "make_image_review_sheet.py"),
            "--input", $InputJson
        )
        if (-not [string]::IsNullOrWhiteSpace($Out)) {
            $args += @("--out", $Out)
        }
        Invoke-ToolPython $args
    }

    "extract-excel-images" {
        Require-PathValue $Excel "-Excel"
        Require-PathValue $OutDir "-OutDir"
        $args = @(
            (Join-Path $scriptsRoot "extract_excel_images.py"),
            "--excel", $Excel,
            "--out-dir", $OutDir,
            "--prefix", $Prefix
        )
        if ($Overwrite) {
            $args += "--overwrite"
        }
        Invoke-ToolPython $args
    }

    { $_ -in @("inspect-excel", "excel-to-json") } {
        Require-PathValue $Excel "-Excel"
        Require-PathValue $OutDir "-OutDir"
        $args = @(
            (Join-Path $scriptsRoot "inspect_excel.py"),
            "--excel", $Excel,
            "--out-dir", $OutDir,
            "--prefix", $Prefix
        )
        if (-not [string]::IsNullOrWhiteSpace($Out)) {
            $args += @("--out", $Out)
        }
        Invoke-ToolPython $args
    }

    "validate" {
        Require-PathValue $InputJson "-InputJson"
        $args = @(
            (Join-Path $scriptsRoot "validate_product_images.py"),
            "--input", $InputJson
        )
        Invoke-ToolPython $args
    }

    "generate" {
        Require-PathValue $InputJson "-InputJson"
        $args = @(
            (Join-Path $scriptsRoot "generate_catalog_excel.py"),
            "--input", $InputJson
        )
        if (-not [string]::IsNullOrWhiteSpace($OutDir)) {
            $args += @("--out-dir", $OutDir)
        }
        if (-not [string]::IsNullOrWhiteSpace($SourceName)) {
            $args += @("--source-name", $SourceName)
        }
        if ($SkipLayoutCheck) {
            $args += @("--skip-layout-check")
        }
        Invoke-ToolPython $args
    }
}
