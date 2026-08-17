param(
    [switch]$SkipPublish,
    [switch]$WordComSmoke
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$solution = Join-Path $root "H2.Ver2.slnx"
$desktopProject = Join-Path $root "src\H2.Desktop\H2.Desktop.csproj"

function Invoke-DotNet {
    & dotnet @args
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet $($args -join ' ') failed with exit code $LASTEXITCODE"
    }
}

Invoke-DotNet build $solution "-v:minimal" --no-incremental
Invoke-DotNet test $solution "-v:minimal" --no-build

if ($WordComSmoke) {
    $env:H2_RUN_WORD_COM_SMOKE = "1"
    Invoke-DotNet test (Join-Path $root "tests\H2.WindowsServices.Tests\H2.WindowsServices.Tests.csproj") "-v:minimal" --no-build --filter "FullyQualifiedName~WordComSmoke"
    Remove-Item Env:\H2_RUN_WORD_COM_SMOKE -ErrorAction SilentlyContinue
}

if (-not $SkipPublish) {
    Invoke-DotNet publish $desktopProject -c Release -r win-x64 --self-contained false -o (Join-Path $root "artifacts\win-x64") "-v:minimal"
    Invoke-DotNet publish $desktopProject -c Release -r osx-arm64 --self-contained false -o (Join-Path $root "artifacts\osx-arm64") "-v:minimal"
    Invoke-DotNet publish $desktopProject -c Release -r osx-x64 --self-contained false -o (Join-Path $root "artifacts\osx-x64") "-v:minimal"
}

Write-Host "H2 Ver2 beta verification completed."
