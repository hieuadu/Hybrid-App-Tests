$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
python -m pip install openpyxl==3.1.5
if ($LASTEXITCODE -ne 0) { throw 'pip failed' }
python tests/make_fixture.py
if ($LASTEXITCODE -ne 0) { throw 'fixture failed' }
New-Item -ItemType Directory -Force vendor,Windows/vendor | Out-Null
npm install --no-save --ignore-scripts exceljs@4.4.0
if ($LASTEXITCODE -ne 0) { throw 'npm failed' }
Copy-Item node_modules/exceljs/dist/exceljs.min.js vendor/
Copy-Item node_modules/exceljs/LICENSE vendor/EXCELJS-LICENSE
$ver='1.0.3650.58'
Invoke-WebRequest "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$ver/microsoft.web.webview2.$ver.nupkg" -OutFile webview2.zip
Expand-Archive webview2.zip -DestinationPath sdk -Force
foreach ($name in @('Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll')) {
    $dll = Get-ChildItem sdk/lib -Recurse -Filter $name | Where-Object {$_.Directory.Name -match '^net4'} | Select-Object -First 1
    if (!$dll) { throw "Missing .NET Framework DLL $name" }
    Copy-Item $dll.FullName Windows/vendor/
}
Copy-Item sdk/runtimes/win-x64/native/WebView2Loader.dll Windows/vendor/
Get-ChildItem sdk -File | Where-Object {$_.Name -match 'license|notice'} | Copy-Item -Destination Windows/vendor/
Copy-Item vendor/EXCELJS-LICENSE Windows/vendor/
