# Video Compare v1.0
Windows x64, .NET Framework 4.8, WebView2 Evergreen Runtime, no administrator required. The portable application is a directory (keep its DLLs and web files together). The app does not download or install anything at runtime.

## FFmpeg dependency
Obtain an IT-approved **Windows x64 FFmpeg build** with ffmpeg.exe, ffprobe.exe, libx264, libvpx and drawtext enabled. Place both executables (and their DLLs if dynamically linked) in the `ffmpeg` subdirectory beside the app. A static build is preferred. FFmpeg is **not redistributed** in this app archive; the external distributor must supply the license and corresponding source required for its exact build. Upstream: https://ffmpeg.org/download.html and https://ffmpeg.org/legal.html. The application's use of the FFmpeg CLI does not replace compliance with any third-party license. Do not install or run any dependency against IT policy. WebView2 SDK and Microsoft license notices accompany its NuGet binaries.

## Usage
1. Open Video_Compare_v1.0.exe. Add matching videos through the native dialog or drop onto the native drop strip. The app validates decoded timestamps for CFR, rejects mismatches and limits to nine sources.
2. Choose layout / padding / title. Select Build preview. A generated WebM composite (up to 1280×720) is played in a single WebView2 element. This eliminates independent player drift, but can take time before playback.
3. Use timeline or frame buttons to decode a specific composite frame via FFmpeg. Frame numbering is 1-based in UI. Preview quality is not the source-quality export.
4. Export video (H.264 MP4, no audio) or PNG at selected frame. Input files are never modified. The export is staged next to the destination, verified by FFprobe and committed only after success. Cancel kills the active FFmpeg process and removes incomplete export.
5. Changing layout invalidates the preview. No auto trimming, time offset, rotation metadata, non-square pixels or VFR in v1.0. Each source is read by native FFmpeg, not browser file picker.

Cache: %LOCALAPPDATA%\VideoCompare\Sessions (session deleted on normal close, if possible) and WebView2 profile. App is unsigned; follow IT rules.
Build: Windows with .NET SDK and .NET Framework 4.8 developer targeting pack; `dotnet build VideoCompare.csproj -c Release`. Restore NuGet during build only.
