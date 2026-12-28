# PDF Input Diagnostic v1.0

Windows x64 / .NET Framework 4.8, native WinForms, single EXE, no installation/admin/network needed by app. Adobe Reader installed separately. This is a new diagnostic, not PDF Editor v1.0.1; the native host avoids WebView2 as a variable. Unsigned EXE; security policy may restrict execution. No NASCA SDK included. No changes to security configuration, no copying or decryption of protected PDF data.

## Test (on authorized synthetic/sample documents only)
1. Open EXE. T01 validates the structure of an in-memory synthetic PDF; not a rendering/parser test. Optionally check permission and save a synthetic sample as a new file, then select it (NASCA may protect the saved sample).
2. Select an authorized PDF. Check the permission checkbox. T02 tests opening a read-only handle, not reading bytes.
3. T03 launches installed Adobe via App Paths; if not found, manually open via Start. Select T03 row and record observed PASS/FAIL.
4. T04 initializes installed AcroPDF control; x64 process cannot host an x86-only in-process control. T05 uses official LoadFile on selected PDF if T04 passed; confirm visual display manually. Close preview to release.
5. T06 checks AcroExch COM registration in both registry views; registration alone does not prove usable OLE. Adobe Reader does not support full Acrobat OLE. No document automation or extraction.
6. T07: manually use Adobe Save As, new filename. T08: manually add and save a comment on an authorized test copy. T09: reopen saved copy in Adobe. Double-click rows or select and click the confirmation button. Only mark PASS if actually observed.
7. C01 records SDK unavailable; vendor's authorized SDK and documents are required for implementation. D excluded.
8. Export a new TXT report. It excludes file names, paths and contents; verify before sharing. Do not upload internal files.
If blocked or denied, stop the affected test. Do not change security settings.

Build: run build.cmd on Windows with .NET Framework compiler. CI builds and runs --self-test for the synthetic fixture and verifies x64 PE. Actual Adobe/NASCA and UI checks must be completed on target PC. No PDF.js validation in this new tool.
