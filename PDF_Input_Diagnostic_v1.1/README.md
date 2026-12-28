# PDF Input Diagnostic v1.1

Native WinForms / .NET Framework 4.8. Two independent offline single EXEs (x64 and x86); use one at a time. Adobe Reader must already be installed. Unsigned build. Do not change security settings, unwrap protected documents, or use internal files in CI.

## Test steps
1. Run x64 on personal PC first, using a synthetic PDF from "Lưu mẫu giả lập". Save it using normal file dialog, select it, then choose machine and sample category. The app cannot determine whether NASCA protects a document.
2. Confirm authorized testing. Click A01, T02, T03 (confirm visible PDF by double-clicking row), T04, T05. T05 logs the precise returned data type plus boolean/int value, if available, and elapsed ms/HRESULT on failure.
3. After LoadFile returns, A04 samples host properties at ~1, 3, 5, 10 seconds (actual elapsed recorded). The app does not examine pixels, capture or extract document content. Click Xác nhận T05 after 10 seconds. Record actual drawing/gray/white/error/toolbar and first visible time if known.
4. Export TXT. Repeat with x86, then on the company PC on authorized samples only. If access denied or blocked, stop that test; do not change policies. For T07–T09 use normal Adobe Reader UI; manual results apply to current sample. T06 detects OLE registration only; C01 requires a supported SDK.
5. TXT omits file names, paths, and document contents. Check before sharing. When LoadFile itself hangs, note that manually; timer starts only when the call returns.

T01 is an in-memory structural fixture check, NOT PDF.js/rendering. A01 uses registered Adobe App Paths and EXE version/architecture metadata; not exhaustive. A02 confirms a visible, sized Windows host, not rendering success. A03 return true/null does not itself prove successful document display. A04 does not auto-detect the displayed page; T05 requires manual visual inspection. A05 is user-reported context. Neither bitness is guaranteed to work on the target PC.

## Build
Windows .NET Framework compiler:
```cmd
%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /out:PDF_Input_Diagnostic_v1.1_x64.exe /reference:System.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll Program.cs
```
Change /platform and output suffix to x86 for other build. GitHub workflow validates PE architecture, runs --self-test and --ui-check, and produces SHA256.txt.
