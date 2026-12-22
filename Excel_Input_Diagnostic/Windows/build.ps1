# Build EXE trên Windows: cần Python 3 và .NET SDK (8 trở lên).
param([string]$OutputDirectory = (Join-Path $PSScriptRoot 'dist'))
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
python (Join-Path $root 'build_html.py') (Join-Path $root 'vendor') (Join-Path $PSScriptRoot 'web/index.html')
if ($LASTEXITCODE -ne 0) { throw "Ghép HTML thất bại." }
$OutputDirectory = [IO.Path]::GetFullPath($OutputDirectory)
$buildDir = Join-Path ([IO.Path]::GetTempPath()) ("checksheet-build-" + [guid]::NewGuid())
try {
    dotnet build (Join-Path $PSScriptRoot 'Excel_Input_Diagnostic.csproj') -c Release -o $buildDir
    if ($LASTEXITCODE -ne 0) { throw "Build thất bại, mã $LASTEXITCODE." }
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $buildDir 'Excel_Input_Diagnostic.exe') -Destination $OutputDirectory
    Get-FileHash -LiteralPath (Join-Path $OutputDirectory 'Excel_Input_Diagnostic.exe')
}
finally { if (Test-Path -LiteralPath $buildDir) { Remove-Item -LiteralPath $buildDir -Recurse -Force } }
