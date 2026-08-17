param(
    [string]$TestDir,
    [string]$OutputDir
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$workspace = Split-Path -Parent $root
$verifierProject = Join-Path $root "tools\H2.RealFileVerifier\H2.RealFileVerifier.csproj"

if ([string]::IsNullOrWhiteSpace($TestDir)) {
    $TestDir = Join-Path $workspace "Test"
}

if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $root ("artifacts\real-file-verification\" + (Get-Date -Format "yyyyMMdd-HHmmss"))
}

function Invoke-DotNet {
    & dotnet @args
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet $($args -join ' ') failed with exit code $LASTEXITCODE"
    }
}

Invoke-DotNet build $verifierProject "-v:minimal" --no-incremental
Invoke-DotNet run --project $verifierProject --no-build -- --test-dir $TestDir --output-dir $OutputDir
