[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$TargetRoot
)

$ErrorActionPreference = "Stop"

$source = Join-Path $PSScriptRoot "product-catalog-excel"
$skillFile = Join-Path $source "SKILL.md"

if (-not (Test-Path -LiteralPath $skillFile)) {
    throw "Cannot find product-catalog-excel skill folder next to this installer."
}

if (-not $TargetRoot) {
    if ($env:CODEX_HOME) {
        $TargetRoot = Join-Path $env:CODEX_HOME "skills"
    } else {
        $TargetRoot = Join-Path $env:USERPROFILE ".codex\skills"
    }
}

New-Item -ItemType Directory -Path $TargetRoot -Force | Out-Null
$target = Join-Path $TargetRoot "product-catalog-excel"

if ($PSCmdlet.ShouldProcess($target, "Install product-catalog-excel skill")) {
    Copy-Item -LiteralPath $source -Destination $TargetRoot -Recurse -Force
}

Write-Output "Installed product-catalog-excel to: $target"
Write-Output "Restart Codex or start a new thread if the skill list was already loaded."
