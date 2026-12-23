# Office COM Roundtrip v1.1.0
Kiểm thử Microsoft Office COM trên Windows x64 (.NET Framework 4.8; Excel và PowerPoint desktop đã cài đặt, có bản quyền và được IT cho phép). Native WinForms, single EXE, không WebView2, không admin, không yêu cầu mạng từ app. Office có thể có yêu cầu riêng. EXE chưa ký số.

1. Lưu công việc đang làm, đóng Excel/PowerPoint trước khi thử. Chọn file mẫu không có thông tin mật, được IT cho phép.
2. Open / Read: chọn XLSX / XLS / CSV / PPT / PPTX, xem D1–D3. Chương trình mở read-only và đọc UsedRange/A1 hoặc Slides/Shapes; không hiển thị toàn bộ tài liệu.
3. Save As / Verify: chọn tên khác chưa tồn tại, cùng phần mở rộng. Nguồn được mở lại read-only; chính Office COM lưu bản mới, không sao chép bytes bằng C#.
4. Xem D4, D5/D6: mở lại bản lưu bằng Office COM và kiểm tra số sheet/slide. Không kiểm từng công thức, ký số, đối tượng, dữ liệu, layout hoặc nhãn bảo mật; cần mở bằng Office để kiểm tra trực quan.
5. Nếu FAIL/WARN, ghi chặng và mã lỗi để trao đổi với IT. Không thử vượt quyền/chính sách, không hạ Protected View, không tắt NASCA, không chỉnh Registry/Trust Center, không yêu cầu admin. Nếu hộp thoại Office xuất hiện, hủy nếu không được phép. COM có thể chờ hộp thoại; không kill Office.
6. CSV xuất UTF-8 bằng Excel; cách diễn giải ngày, số 0 đầu, dấu phân cách và ký tự có thể thay đổi; kiểm tra trước khi dùng. XLS/PPT cũ có thể chứa macro/tính năng cũ; chỉ dùng tài liệu tin cậy và được phép. AutomationSecurity=ForceDisable khi mở, khôi phục ngay; Excel XLM có thể vẫn yêu cầu xác nhận từ Office. Các chính sách bảo mật của Office vẫn áp dụng. Không đảm bảo Office không cập nhật dữ liệu ngoài đối với PowerPoint; thử trên PC offline với tài liệu mẫu không có liên kết ngoài.
7. Không ghi đè file có sẵn. Nếu lưu lỗi mà Office đã tạo file đích, app không xóa; kiểm tra hoặc bỏ file đó thủ công khi được phép.

## Tái build offline
Chạy build.cmd trên Windows x64 có .NET Framework 4.x (mục tiêu máy đích 4.8). C# compiler Framework64 có sẵn, không tải SDK hay thư viện. File EXE trong dist. Tùy IT, chạy trên máy build được phép. Lệnh self-test: dist\Office_COM_Roundtrip_v1.1.0.exe --self-test (chỉ test định dạng và bảo vệ đường dẫn, không test COM). 
## Ma trận nghiệm thu PC đích
Mỗi 5 định dạng thử: D1 PASS -> D2 PASS -> D3 PASS -> D4 PASS -> D5/D6 PASS. Thử thêm đường dẫn tiếng Việt, hủy dialog, file đích đã tồn tại, file bị khóa/chính sách từ chối. Xác nhận nguồn không thay đổi và bản lưu mở đúng bằng Office. Không dùng file nghiệp vụ thật khi chưa được IT đồng ý.


v1.1.0: XLSX/XLS: select E1 SaveCopyAs or E2 SaveAs before saving. Use distinct new destination names. No automatic fallback; stop if IT denies access. CSV always uses SaveAs. Logs contain local paths; redact before sharing.


## v1.1.0 — Word / PDF / CADian 2024
- DOC/DOCX: close Word, Open / Read, then Save As / Verify. Read-only source, SaveAs2 with original recognized SaveFormat, new path only, reopened structural counts (paragraphs/tables/sections). No guarantee of exact formatting or labels.
- PDF: Windows PDF handler launch only, user confirms Reader appears. No COM read or PDF save. Reader cannot do full OLE automation. Do not change the default handler or security settings. Save button disabled.
- DWG/DXF: **experimental**. Start CADian 2024 yourself and open an approved synthetic drawing read-only using its UI; then select that exact path in app. App attaches to ICAD.Application, checks ActiveDocument.FullName, reads ModelSpace, Layers, Blocks counts. D2 is manual open, not COM Open. Save requires CADian exposes ReadOnly and Saved, and both are true. DWG SaveAs default version may change file format version; DXF Export is experimental, not guaranteed to preserve all objects. If API signature/property is unavailable or policy blocks the operation, stop, do not retry via another method. D5/D6 CAD requires manually reopen output read-only in CADian then Open / Read in app again and compare counts. The app never quits CADian or closes the user's active drawing. SaveAs may rename the open drawing. Do not use real company drawings at this stage.
- Excel: retains E1 and E2 from v1.0.1. Configured EnableEvents is no longer changed (allow existing add-ins and events to operate); retest Excel regression.
- No bypass of protected files, no alternative raw copy, no elevated permissions, no change to NASCA or security policies. Use only authorized sample documents. Forward sanitized logs to IT; remove internal paths before sharing.
- Build self-test verifies format / destination validation only. Word, CADian and Reader require installed apps and on-device tests. No claim of verified COM integration until those tests pass.
