# Build both boot (net35) and host (net4x). Keep pure ASCII.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
& (Join-Path $root "boot\build.ps1")
& (Join-Path $root "host\build.ps1")

# Native dependency: the build only produces managed exes, but the installer references
# build\host\pdfium.dll (iss [Files]). Copy it from bin\ so a clean build-all can be
# packaged directly instead of failing at ISCC with "Source file ... does not exist".
$pdfium = Join-Path $root "bin\pdfium.dll"
$pdfiumOut = Join-Path $root "build\host\pdfium.dll"
if ((Test-Path $pdfium) -and -not (Test-Path $pdfiumOut)) {
  Copy-Item $pdfium $pdfiumOut -Force
  Write-Host ("OK: " + $pdfiumOut)
}
Write-Host "ALL DONE"
