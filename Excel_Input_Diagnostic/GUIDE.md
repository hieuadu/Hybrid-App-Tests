# Excel Input Diagnostic 1.1.0
Windows x64, .NET Framework 4.8 and Microsoft Edge WebView2 Runtime (installed); desktop Excel required for COM tests. No administrator or internet required at runtime. Unsigned diagnostic EXE; WebView2 loader and profile are stored under LocalAppData.
- Test A: embedded synthetic XLSX.
- Test B: select an XLSX/XLS/CSV; compare hashes, detect headers; ZIP/ExcelJS only for XLSX.
- Test D: select an IT-authorized file and confirm permission. Excel opens read-only, no update links, macros disabled; only bounded preview of values/formulas. If refused, stop; ask IT. Do not bypass DRM or Protected View. Do not use this tool to access content contrary to corporate policy.
- D6: creates a new synthetic XLSX only (no input data), then reopens to verify B2=42.
- D8: paste permitted TSV into the text box; verifies shape only and clears input.
- Reports omit COM cell content and selected filename. Raw parser errors may still contain details; review before sharing. Do not send internal data to the public repository.
- COM preview max 10 sheets, 5 rows x 10 cols, long strings truncated. Excel COM availability and actual policy behavior require testing on authorized target PC.
Build on Windows: `./prepare.ps1`, `./Windows/build.ps1`. Dependencies downloaded only at build; CI uses synthetic data.
