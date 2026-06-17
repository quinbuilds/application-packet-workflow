$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$toolsPath = Join-Path $repoRoot ".tools"

if (Test-Path $toolsPath) {
    $env:PATH = "$toolsPath;$env:PATH"
    Write-Host "Added relative tools path: .\.tools"
} else {
    Write-Host "No .\.tools directory found. Nothing added."
}
