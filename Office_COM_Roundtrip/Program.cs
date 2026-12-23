using System;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using System.Reflection;

[assembly: AssemblyTitle("Office COM Roundtrip")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]

namespace OfficeComRoundtrip {
    internal sealed class MainForm : Form {
        readonly Button open = new Button(), save = new Button();
        readonly TextBox log = new TextBox(), filename = new TextBox();
        readonly ComboBox method = new ComboBox();
        readonly Label status = new Label();
        string source;
        bool busy, readOk;
        internal MainForm() {
            Text = "Office COM Roundtrip v1.1.0";
            MinimumSize = new Size(740, 470);
            Size = new Size(860, 560);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 10);
            BackColor = Color.FromArgb(245, 247, 250);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18), RowCount = 6, ColumnCount = 1 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            Controls.Add(layout);
            var heading = new Label { Text = "Office / CAD · Open / Save As", Font = new Font("Segoe UI", 18, FontStyle.Bold), Dock = DockStyle.Fill, ForeColor = Color.FromArgb(27,42,66) };
            layout.Controls.Add(heading, 0, 0);
            var hint = new Label { Text = "XLSX / XLS / CSV · PPT / PPTX · DOC / DOCX · PDF · DWG / DXF\r\nOffice: đóng trước khi thử. CADian: mở file mẫu read-only trước. PDF: chỉ xem.", Dock = DockStyle.Fill };
            layout.Controls.Add(hint, 0, 1);
            filename.ReadOnly = true; filename.Dock = DockStyle.Fill; filename.Text = "Chưa chọn file";
            layout.Controls.Add(filename, 0, 2);
            var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            open.Text = "Open / Read"; save.Text = "Save As / Verify"; save.Enabled = false;
            foreach (Button b in new [] {open, save}) { b.Size = new Size(165, 39); b.FlatStyle = FlatStyle.Flat; b.BackColor = Color.White; bar.Controls.Add(b); }
            method.DropDownStyle = ComboBoxStyle.DropDownList; method.Width = 220;
            method.Items.AddRange(new object[] { "E1 - SaveCopyAs", "E2 - SaveAs" }); method.SelectedIndex = 0; method.Enabled = false; bar.Controls.Add(method);
            layout.Controls.Add(bar, 0, 3);
            log.Multiline = true; log.ReadOnly = true; log.ScrollBars = ScrollBars.Both; log.WordWrap = true; log.Dock = DockStyle.Fill; log.BackColor = Color.White;
            log.Text = "Chọn file Office được phép thử. Không ghi đè nguồn hoặc file đích đã tồn tại.\r\n";
            layout.Controls.Add(log, 0, 4);
            status.Text = "Sẵn sàng"; status.Dock = DockStyle.Fill; status.ForeColor = Color.FromArgb(73, 89, 107);
            layout.Controls.Add(status, 0, 5);
            open.Click += SelectSource;
            save.Click += SelectDestination;
            FormClosing += delegate(object sender, FormClosingEventArgs e) {
                if (busy) { e.Cancel = true; MessageBox.Show(this, "Ứng dụng đang xử lý. Nếu có hộp thoại, hãy xử lý hoặc hủy tại đó."); }
            };
        }
        void SelectSource(object sender, EventArgs e) {
            using (var d = new OpenFileDialog { Filter = "Supported files|*.xlsx;*.xls;*.csv;*.ppt;*.pptx;*.doc;*.docx;*.pdf;*.dwg;*.dxf", CheckFileExists = true, Multiselect = false }) {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                source = d.FileName; filename.Text = source; readOk = false;
                log.Clear();
                StartRun(null);
            }
        }
        void SelectDestination(object sender, EventArgs e) {
            if (!readOk) return;
            string ext = OfficeCom.Ext(source);
            if ((ext == ".dwg" || ext == ".dxf") && MessageBox.Show(this, "Chỉ thử bản vẽ mẫu được phép, đang mở read-only trong CADian. SaveAs DWG có thể đổi phiên bản; DXF là Export. Không tiếp tục nếu quyền lưu bị từ chối.", "CADian diagnostic", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            if (ext == ".csv" && MessageBox.Show(this, "CSV sẽ được Excel lưu theo UTF-8, có thể thay đổi dấu phân cách, số 0 đầu, cách nhận dạng ngày và dữ liệu. Chỉ dùng file mẫu được phép. Tiếp tục?", "CSV", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            using (var d = new SaveFileDialog { Filter = ext.TrimStart('.').ToUpperInvariant() + " (*" + ext + ")|*" + ext, DefaultExt = ext.TrimStart('.'), AddExtension = true, OverwritePrompt = true, CheckPathExists = true, FileName = Path.GetFileNameWithoutExtension(source) + "_saved" + ext, InitialDirectory = Path.GetDirectoryName(source) }) {
                if (d.ShowDialog(this) != DialogResult.OK) return;
                try { OfficeCom.Validate(source, d.FileName); }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Không thể lưu", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                Append("\r\n--- Lưu và mở lại bản mới ---");
                Append("Đích: " + d.FileName);
                StartRun(d.FileName);
            }
        }
        void Append(string value) { log.AppendText(value + "\r\n"); }
        void StartRun(string dest) {
            busy = true; open.Enabled = false; save.Enabled = false;
            status.Text = dest == null ? "Đang đọc qua COM..." : "Đang lưu và mở lại qua COM...";
            string s = source;
            bool useSaveAs = method.SelectedIndex == 1;
            method.Enabled = false;
            Thread worker = new Thread(delegate() {
                bool ok = true;
                try {
                    OfficeCom.Run(s, dest, delegate(string line) {
                        if (line.StartsWith("FAIL") || line.StartsWith("WARN")) ok = false;
                        BeginInvoke((Action)delegate { Append(line); });
                    }, useSaveAs);
                } catch (Exception e) {
                    ok = false;
                    BeginInvoke((Action)delegate { Append("FAIL | " + e.Message); });
                } finally {
                    bool pass = ok;
                    BeginInvoke((Action)delegate {
                        busy = false; open.Enabled = true;
                        if (dest == null) readOk = pass;
                        save.Enabled = readOk && OfficeCom.Ext(source) != ".pdf";
                        method.Enabled = readOk && (OfficeCom.Ext(source) == ".xlsx" || OfficeCom.Ext(source) == ".xls");
                        status.Text = pass ? (OfficeCom.Ext(source) == ".pdf" ? "Đã gửi yêu cầu mở PDF — xác nhận bằng mắt" : (dest == null ? "Đã đọc — có thể Save As" : ((OfficeCom.Ext(source) == ".dwg" || OfficeCom.Ext(source) == ".dxf") ? "CADian đã lưu — cần mở lại thủ công" : "Đã lưu và mở lại thành công"))) : "Có lỗi/cảnh báo — xem từng bước";
                    });
                }
            });
            worker.SetApartmentState(ApartmentState.STA);
            worker.IsBackground = true;
            worker.Start();
        }
    }

    internal static class Program {
        [STAThread]
        static int Main(string[] args) {
            if (args.Length == 1 && args[0] == "--self-test") {
                string root = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(root);
                try {
                    foreach (string ext in new [] {".xlsx", ".xls", ".csv", ".ppt", ".pptx", ".doc", ".docx", ".dxf", ".dwg", ".pdf"}) {
                        var src = Path.Combine(root, "source" + ext);
                        File.WriteAllText(src, "synthetic path-only test");
                        if (ext == ".pdf") {
                            OfficeCom.Validate(src, null);
                            bool rejectPdf = false;
                            try { OfficeCom.Validate(src, Path.Combine(root,"out.pdf")); } catch (InvalidOperationException) { rejectPdf = true; }
                            if (!rejectPdf) return 5;
                            continue;
                        }
                        OfficeCom.Validate(src, Path.Combine(root, "out" + ext));
                        bool rejected = false;
                        try { OfficeCom.Validate(src, src); } catch (IOException) { rejected = true; }
                        if (!rejected || !OfficeCom.Supported(ext)) return 1;
                        rejected = false;
                        try { OfficeCom.Validate(src, Path.Combine(root,"wrong.txt")); } catch (InvalidOperationException) { rejected = true; }
                        if (!rejected) return 2;
                        var existing = Path.Combine(root,"exists" + ext);
                        File.WriteAllText(existing,"existing");
                        rejected = false;
                        try { OfficeCom.Validate(src,existing); } catch (IOException) { rejected = true; }
                        if (!rejected || File.ReadAllText(existing) != "existing") return 3;
                    }
                    return OfficeCom.Supported(".txt") ? 4 : 0;
                } finally { Directory.Delete(root, true); }
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }
    }
}
