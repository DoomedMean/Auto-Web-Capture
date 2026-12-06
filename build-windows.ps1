$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$buildDir = Join-Path $PSScriptRoot 'build'
$outputFile = Join-Path $buildDir 'AutoWebCapture.exe'
$stageDir = Join-Path $buildDir ('.build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
try {
    python -m nuitka `
        --mode=onefile `
        '--onefile-tempdir-spec={CACHE_DIR}\AutoWebCapture\payload' `
        --zig `
        --assume-yes-for-downloads `
        --windows-console-mode=attach `
        --enable-plugin=tk-inter `
        --playwright-include-browser=none `
        --include-package=handlers `
        --python-flag=no_docstrings `
        --remove-output `
        --output-filename=AutoWebCapture.exe `
        "--output-dir=$stageDir" `
        main.py
    if ($LASTEXITCODE -ne 0) { throw 'Nuitka compilation failed.' }

    $stagedFile = Join-Path $stageDir 'AutoWebCapture.exe'
    if (Test-Path -LiteralPath $outputFile) {
        [System.IO.File]::Replace($stagedFile, $outputFile, (Join-Path $stageDir 'previous.exe'))
    } else {
        [System.IO.File]::Move($stagedFile, $outputFile)
    }
} finally {
    Remove-Item -LiteralPath $stageDir -Recurse -Force
}
Write-Host "Windows application ready: $outputFile"
