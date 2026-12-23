using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace OfficeComRoundtrip {
    internal static class OfficeCom {
        internal static bool IsExcel(string ext) {
            return ext == ".xlsx" || ext == ".xls" || ext == ".csv";
        }
        internal static bool Supported(string ext) {
            return IsExcel(ext) || ext == ".ppt" || ext == ".pptx" || ext == ".doc" || ext == ".docx" || ext == ".pdf" || ext == ".dwg" || ext == ".dxf";
        }
        internal static string Ext(string path) { return Path.GetExtension(path).ToLowerInvariant(); }
        internal static void Validate(string source, string dest) {
            string ext = Ext(source);
            if (!Supported(ext)) throw new InvalidOperationException("Định dạng không hỗ trợ.");
            if (!File.Exists(source)) throw new IOException("Không tìm thấy hoặc không có quyền truy cập file nguồn.");
            if (dest != null) {
                if (ext == ".pdf") throw new InvalidOperationException("PDF Reader: COM save not supported.");
                if (!Directory.Exists(Path.GetDirectoryName(Path.GetFullPath(dest)))) throw new IOException("Destination directory does not exist.");
                if (Ext(dest) != ext) throw new InvalidOperationException("File đích phải cùng phần mở rộng.");
                if (String.Equals(Path.GetFullPath(source), Path.GetFullPath(dest), StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Không được ghi đè file nguồn.");
                if (File.Exists(dest) || Directory.Exists(dest)) throw new IOException("File đích đã tồn tại. Chọn tên mới.");
            }
        }
        static void Release(object obj) {
            if (obj != null && Marshal.IsComObject(obj)) try { Marshal.FinalReleaseComObject(obj); } catch {}
        }
        static object Create(string progId) {
            Type type = Type.GetTypeFromProgID(progId);
            if (type == null) throw new InvalidOperationException(progId + " chưa được đăng ký. Cần Microsoft Office desktop.");
            return Activator.CreateInstance(type);
        }
        static void Close(ref object doc, bool excel) {
            if (doc == null) return;
            try { if (excel) ((dynamic)doc).Close(false); else ((dynamic)doc).Close(); }
            finally { Release(doc); doc = null; }
        }
        static object Open(object app, object collection, string path, bool excel) {
            dynamic a = app;
            int prior = (int)a.AutomationSecurity;
            object opened = null;
            try {
                a.AutomationSecurity = 3;
                if (excel)
                    opened = ((dynamic)collection).Open(path, UpdateLinks:0, ReadOnly:true, AddToMru:false, Notify:false);
                else
                    opened = ((dynamic)collection).Open(path, -1, 0, 0); // ReadOnly, Untitled, WithWindow
                return opened;
            } finally {
                try { a.AutomationSecurity = prior; }
                catch { if (opened != null) Close(ref opened, excel); throw; }
            }
        }
        static string Inspect(object doc, bool excel, out int count) {
            object items = null, item = null, range = null, shapes = null, rows = null, cols = null;
            try {
                if (excel) {
                    items = ((dynamic)doc).Worksheets;
                    count = (int)((dynamic)items).Count;
                    if (count == 0) throw new InvalidDataException("Không có worksheet.");
                    item = ((dynamic)items).Item[1];
                    range = ((dynamic)item).UsedRange;
                    rows = ((dynamic)range).Rows;
                    cols = ((dynamic)range).Columns;
                    int nr = (int)((dynamic)rows).Count;
                    int nc = (int)((dynamic)cols).Count;
                    // Actual COM Value2 read, but bounded to a single cell; never transfer entire workbook.
                    object cell = null;
                    try {
                        cell = ((dynamic)item).Range["A1"];
                        object value = ((dynamic)cell).Value2;
                        return count + " worksheet; sheet đầu: " + nr + " × " + nc + " ô UsedRange; A1 " +
                            (value == null ? "trống" : "đọc thành công");
                    } finally { Release(cell); }
                }
                items = ((dynamic)doc).Slides;
                count = (int)((dynamic)items).Count;
                if (count == 0) return "0 slide (presentation trống)";
                item = ((dynamic)items).Item(1);
                shapes = ((dynamic)item).Shapes;
                int n = (int)((dynamic)shapes).Count;
                return count + " slide; slide đầu: " + n + " shape";
            } finally { Release(cols); Release(rows); Release(shapes); Release(range); Release(item); Release(items); }
        }
        internal static void Run(string source, string dest, Action<string> log, bool useSaveAs = false) {
            if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
                throw new InvalidOperationException("COM cần STA.");
            string kind = Ext(source);
            if (kind == ".doc" || kind == ".docx") { ExtraCom.RunWord(source, dest, log); return; }
            if (kind == ".dwg" || kind == ".dxf") { ExtraCom.RunCad(source, dest, log); return; }
            if (kind == ".pdf") { ExtraCom.RunPdf(source, dest, log); return; }
            var timer = System.Diagnostics.Stopwatch.StartNew();
            Action<string> sink = log;
            log = line => sink("" + line + "\r\nElapsed: " + timer.ElapsedMilliseconds + " ms");
            string stage = "Kiểm tra đường dẫn";
            bool excel = IsExcel(Ext(source)), canQuit = false, saved = false;
            object app = null, collection = null, doc = null;
            try {
                Validate(source, dest);
                log("INFO | Source: " + source + "\r\nDestination: " + (dest ?? "(read only)"));
                // Refuse existing Office instances rather than altering their documents/settings.
                string prog = excel ? "Excel.Application" : "PowerPoint.Application";
                stage = "D1 — Khởi tạo " + prog;
                object active = null;
                try { active = Marshal.GetActiveObject(prog); }
                catch (COMException e) { if (unchecked((uint)e.HResult) != 0x800401E3u) throw; }
                if (active != null) {
                    Release(active);
                    throw new InvalidOperationException("Hãy lưu công việc và đóng ứng dụng Office tương ứng trước khi thử.");
                }
                app = Create(prog);
                collection = excel ? ((dynamic)app).Workbooks : ((dynamic)app).Presentations;
                if ((int)((dynamic)collection).Count != 0)
                    throw new InvalidOperationException("Office đang có tài liệu mở. Hãy lưu và đóng trước khi thử.");
                canQuit = true;
                log("PASS | D1 — " + prog + " " + Convert.ToString(((dynamic)app).Version));
                stage = "D2 — Mở nguồn read-only";
                doc = Open(app, collection, source, excel);
                if (excel && !(bool)((dynamic)doc).ReadOnly)
                    throw new InvalidOperationException("Excel không mở ở chế độ chỉ đọc.");
                if (!excel && (int)((dynamic)doc).ReadOnly != -1)
                    throw new InvalidOperationException("PowerPoint không mở ở chế độ chỉ đọc.");
                log("PASS | D2 — Đã mở file chỉ đọc.");
                stage = "D3 — Đọc cấu trúc tài liệu";
                int count;
                log("PASS | D3 — " + Inspect(doc, excel, out count));
                if (dest == null) return;
                stage = "D4 — Lưu qua Office COM";
                Validate(source, dest); // reject existing output again just before save
                string ext = Ext(source);
                if (excel) {
                    int format = ext == ".csv" ? 62 : ext == ".xls" ? 56 : 51;
                    bool saveAs = ext == ".csv" || useSaveAs;
                    log("INFO | " + (saveAs ? "E2 SaveAs" : "E1 SaveCopyAs") + "; ReadOnly=" + ((dynamic)doc).ReadOnly + "; source format=" + ((dynamic)doc).FileFormat + "; target format=" + (saveAs ? format.ToString() : "original"));
                    if (saveAs)
                        ((dynamic)doc).SaveAs(dest, format, AddToMru:false, Local:true);
                    else
                        ((dynamic)doc).SaveCopyAs(dest);
                } else {
                    ((dynamic)doc).SaveCopyAs(dest, ext == ".ppt" ? 1 : 24);
                }
                saved = true;
                log("PASS | D4 — Office đã trả về thành công khi lưu.");
                stage = "D5 — Đóng và mở lại bản lưu";
                Close(ref doc, excel);
                // Read via Office only, no raw I/O copy/decryption or alternate fallback.
                doc = Open(app, collection, dest, excel);
                stage = "D6 — Kiểm tra cấu trúc bản lưu";
                int count2;
                string info = Inspect(doc, excel, out count2);
                if (count != count2) throw new InvalidDataException("Số worksheet/slide thay đổi.");
                log("PASS | D5/D6 — Mở lại được; " + info);
                log("HOÀN TẤT | Đã lưu và kiểm tra mở lại. Không xác nhận nội dung từng ô/shape giống tuyệt đối.");
            } catch (Exception ex) {
                log("FAIL | " + stage + " — " + ex.GetType().Name + " (0x" + ex.HResult.ToString("X8") + ")\r\n" + ex.Message);
                if (saved || (dest != null && File.Exists(dest)))
                    log("LƯU Ý | Có file đích; chưa xác nhận toàn bộ. Kiểm tra bằng Office và IT trước khi sử dụng.");
                else log("DỪNG | Không thử cơ chế thay thế hay thay đổi chính sách IT.");
            } finally {
                try { Close(ref doc, excel); } catch (Exception e) { log("WARN | Không đóng được tài liệu: " + e.GetType().Name); }
                if (canQuit && collection != null) {
                    try { if ((int)((dynamic)collection).Count == 0) ((dynamic)app).Quit(); }
                    catch { log("WARN | Không thoát được phiên Office; kiểm tra ứng dụng Office."); }
                }
                Release(collection); Release(app);
            }
        }
    }
}
