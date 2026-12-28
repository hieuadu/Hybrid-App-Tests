using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Program {
    [STAThread] static int Main(string[] args) {
        if(args.Length == 1 && args[0] == "--self-test") {
            byte[] sample=Fixture.Make();
            if(!Fixture.Valid(sample) || Fixture.Valid(new byte[0])) return 1;
            sample[0]=0;
            if(Fixture.Valid(sample)) return 2;
            if(Diagnostic.ReturnInfo(true)!="Boolean: True" || Diagnostic.ReturnInfo(false)!="Boolean: False" || Diagnostic.ReturnInfo(null)!="null/void") return 3;
            return 0;
        }
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        if(args.Length == 1 && args[0] == "--ui-check") {
            using(var f=new Diagnostic()){f.CreateControl(); if(!f.UiCheck()) return 4;} return 0;
        }
        Application.Run(new Diagnostic()); return 0;
    }
}
internal static class Fixture {
    internal static byte[] Make() {
        var b = new StringBuilder("%PDF-1.4\n");
        var stream = "BT /F1 24 Tf 72 700 Td (PDF Diagnostic - synthetic sample) Tj ET\n";
        string[] obj = {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Length "+stream.Length+" >>\nstream\n"+stream+"endstream"
        };
        var offsets=new List<int>();
        for(int i=0;i<obj.Length;i++){offsets.Add(b.Length);b.Append((i+1)+" 0 obj\n"+obj[i]+"\nendobj\n");}
        int x=b.Length;b.Append("xref\n0 6\n0000000000 65535 f \n");
        foreach(int o in offsets)b.Append(o.ToString("D10",System.Globalization.CultureInfo.InvariantCulture)+" 00000 n \n");
        b.Append("trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n"+x+"\n%%EOF\n");
        return Encoding.ASCII.GetBytes(b.ToString());
    }
    internal static bool Valid(byte[] bytes) {
        string s=Encoding.ASCII.GetString(bytes);
        if(!s.StartsWith("%PDF-1.4\n") || !s.EndsWith("%%EOF\n"))return false;
        int pos=s.LastIndexOf("startxref\n",StringComparison.Ordinal);int x;
        if(pos<0)return false;
        int end=s.IndexOf('\n',pos+10);
        if(end<0 || !int.TryParse(s.Substring(pos+10,end-pos-10),out x) || x<0 || x>=pos)return false;
        string[] lines=s.Substring(x).Split('\n');
        if(lines.Length<9 || lines[0]!="xref" || lines[1]!="0 6")return false;
        for(int i=1;i<=5;i++){int o;if(lines[i+2].Length<10 || !int.TryParse(lines[i+2].Substring(0,10),out o)||o<0||o>=x||!s.Substring(o).StartsWith(i+" 0 obj\n"))return false;}
        return s.Contains("/Type /Page ") && s.Contains("PDF Diagnostic - synthetic sample");
    }
}
internal sealed class PdfHost : AxHost {
    internal PdfHost(string clsid):base(clsid){}
    internal object ControlObject(){return GetOcx();}
    internal object LoadPdf(string path){object o=GetOcx();return o.GetType().InvokeMember("LoadFile",BindingFlags.InvokeMethod,null,o,new object[]{path});}
}
internal sealed class Diagnostic : Form {
    readonly DataGridView grid=new DataGridView();
    readonly Label selected=new Label(), footer=new Label();
    readonly Panel preview=new Panel();
    readonly CheckBox permission=new CheckBox();
    readonly Dictionary<string,int> rows=new Dictionary<string,int>();
    string file; PdfHost host;
    readonly ComboBox machine=new ComboBox(), fixtureKind=new ComboBox();
    readonly Timer watchTimer=new Timer();
    readonly Stopwatch watchClock=new Stopwatch();
    readonly int[] milestones={1,3,5,10};
    int nextMilestone; string timingLog="", loadSummary="";
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern bool GetBinaryType(string applicationName,out uint binaryType);
    readonly string[] ids={"T01","T02","T03","T04","T05","T06","T07","T08","T09","C01","A01","A02","A03","A04","A05"};
    readonly string[] names={"Mẫu PDF trong bộ nhớ (cấu trúc)","FileStream: mở handle đọc (không đọc byte)","Mở trực tiếp trong Adobe Reader","ActiveX: đăng ký / khởi tạo","ActiveX: LoadFile / xem trang","COM: đăng ký AcroExch","Save As trong Adobe Reader","Annotation trong Adobe Reader","Mở lại bản đã Save As","NASCA SDK: thông tin tích hợp","Phiên bản Adobe / kiến trúc","ActiveX: trạng thái host","LoadFile: kiểu / giá trị / thời gian","Theo dõi host 1/3/5/10 giây","Môi trường và loại mẫu"};
    public Diagnostic(){
        Text="PDF Input Diagnostic v1.1 | Offline";Width=1320;Height=840;MinimumSize=new Size(800,590);
        Font=new Font("Segoe UI",10);BackColor=Color.White;StartPosition=FormStartPosition.CenterScreen;
        var root=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=7,Padding=new Padding(12)};
        root.RowStyles.Add(new RowStyle(SizeType.Absolute,42));root.RowStyles.Add(new RowStyle(SizeType.Absolute,32));root.RowStyles.Add(new RowStyle(SizeType.Absolute,35));root.RowStyles.Add(new RowStyle(SizeType.Absolute,40));root.RowStyles.Add(new RowStyle(SizeType.Absolute,100));root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.Absolute,42));
        Controls.Add(root);
        root.Controls.Add(new Label{Text="PDF Input Diagnostic  /  v1.1",Font=new Font("Segoe UI",19,FontStyle.Bold),Dock=DockStyle.Fill,ForeColor=Color.FromArgb(25,43,63)},0,0);
        selected.Text="Chưa chọn PDF  |  Windows "+(Environment.Is64BitOperatingSystem?"64":"32")+"-bit / App "+(Environment.Is64BitProcess?"64":"32")+"-bit";selected.Dock=DockStyle.Fill;selected.AutoEllipsis=true;root.Controls.Add(selected,0,1);
        permission.Text="Tôi được phép kiểm thử tài liệu và các giao diện Adobe trên máy này.";permission.Dock=DockStyle.Fill;root.Controls.Add(permission,0,2);
        var context=new FlowLayoutPanel{Dock=DockStyle.Fill,WrapContents=false,AutoScroll=true};
        context.Controls.Add(new Label{Text="Máy:",AutoSize=true,Margin=new Padding(3,8,3,0)});
        machine.DropDownStyle=ComboBoxStyle.DropDownList;machine.Width=155;machine.Items.AddRange(new object[]{"Chưa xác định","Cá nhân","Công ty"});machine.SelectedIndex=0;context.Controls.Add(machine);
        context.Controls.Add(new Label{Text="Mẫu:",AutoSize=true,Margin=new Padding(12,8,3,0)});
        fixtureKind.DropDownStyle=ComboBoxStyle.DropDownList;fixtureKind.Width=235;fixtureKind.Items.AddRange(new object[]{"Chưa xác định","PDF tự tạo (có thể có NASCA)","PDF mẫu được phép"});fixtureKind.SelectedIndex=0;context.Controls.Add(fixtureKind);
        root.Controls.Add(context,0,3);
        var buttons=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoScroll=true,WrapContents=true};
        Add(buttons,"Chọn PDF",Choose);Add(buttons,"T01 Mẫu",Baseline);Add(buttons,"Lưu mẫu giả lập",SaveFixture);
        Add(buttons,"A01 Thông tin Adobe",Inventory);Add(buttons,"T02 Handle",Probe);Add(buttons,"T03 Adobe",OpenAdobe);Add(buttons,"T04 ActiveX",Activate);Add(buttons,"T05 Xem",Load);Add(buttons,"T06 COM",Com);
        Add(buttons,"Xác nhận T05",ConfirmView);Add(buttons,"Đóng preview",ClosePreview);Add(buttons,"Xuất báo cáo",Export);Add(buttons,"Reset",Reset);
        root.Controls.Add(buttons,0,4);
        var split=new SplitContainer{Dock=DockStyle.Fill,Orientation=Orientation.Vertical,SplitterWidth=8};root.Controls.Add(split,0,5);
        grid.Dock=DockStyle.Fill;grid.AllowUserToAddRows=false;grid.AllowUserToDeleteRows=false;grid.ReadOnly=true;grid.RowHeadersVisible=false;grid.MultiSelect=false;grid.SelectionMode=DataGridViewSelectionMode.FullRowSelect;grid.AutoSizeRowsMode=DataGridViewAutoSizeRowsMode.AllCells;grid.DefaultCellStyle.WrapMode=DataGridViewTriState.True;
        grid.Columns.Add("id","ID");grid.Columns.Add("test","Phép thử");grid.Columns.Add("state","Kết quả");grid.Columns.Add("detail","Chi tiết");
        grid.Columns[0].Width=48;grid.Columns[1].AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;grid.Columns[1].FillWeight=43;grid.Columns[2].Width=112;grid.Columns[3].AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;grid.Columns[3].FillWeight=57;
        for(int i=0;i<ids.Length;i++)rows.Add(ids[i],grid.Rows.Add(ids[i],names[i],"CHƯA TEST",""));
        grid.CellDoubleClick+=(s,e)=>{if(e.RowIndex>=0)Manual(grid.Rows[e.RowIndex].Cells[0].Value.ToString());};
        var left=new TableLayoutPanel{Dock=DockStyle.Fill,RowCount=2,ColumnCount=1};left.RowStyles.Add(new RowStyle(SizeType.Percent,100));left.RowStyles.Add(new RowStyle(SizeType.Absolute,44));left.Controls.Add(grid,0,0);
        var manual=new FlowLayoutPanel{Dock=DockStyle.Fill,WrapContents=false,AutoScroll=true};
        Add(manual,"Ghi kết quả dòng đã chọn",()=>{if(grid.CurrentRow!=null)Manual((string)grid.CurrentRow.Cells[0].Value);});left.Controls.Add(manual,0,1);split.Panel1.Controls.Add(left);
        preview.Dock=DockStyle.Fill;preview.BackColor=Color.FromArgb(236,240,244);split.Panel2.Controls.Add(preview);Placeholder();
        Shown+=(s,e)=>{split.SplitterDistance=Math.Max(420,(int)(split.Width*.57));Baseline();};
        footer.Text="Chỉ dùng giao diện được phép. A04 theo dõi host, T05 cần xác nhận trực quan. T07–T09 ghi thủ công.";footer.Dock=DockStyle.Fill;root.Controls.Add(footer,0,6);
        watchTimer.Interval=200;watchTimer.Tick+=(s,e)=>WatchTick();
        machine.SelectedIndexChanged+=(s,e)=>UpdateContext();fixtureKind.SelectedIndexChanged+=(s,e)=>UpdateContext();UpdateContext();
        FormClosed+=(s,e)=>{watchTimer.Stop();watchTimer.Dispose();};
    }
    internal bool UiCheck(){return grid.Rows.Count==15 && rows.ContainsKey("A04") && rows.ContainsKey("A05") && machine.Items.Count==3;}
    void UpdateContext(){Set("A05",machine.SelectedIndex>0 && fixtureKind.SelectedIndex>0?"ĐÃ GHI":"CẦN XÁC NHẬN","Máy: "+machine.Text+"; mẫu: "+fixtureKind.Text+" (do người dùng khai báo).");}
    void Add(FlowLayoutPanel panel,string text,Action action){var b=new Button{Text=text,AutoSize=true,Height=32,FlatStyle=FlatStyle.Flat,Margin=new Padding(3)};b.Click+=(s,e)=>{try{action();}catch(Exception ex){MessageBox.Show("Lỗi: "+Error(ex),"Diagnostic",MessageBoxButtons.OK,MessageBoxIcon.Warning);}};panel.Controls.Add(b);}
    static string Error(Exception ex){while(ex is TargetInvocationException && ex.InnerException!=null)ex=ex.InnerException;return ex.GetType().Name+" (0x"+ex.HResult.ToString("X8")+")";}
    void Set(string id,string status,string detail){var r=grid.Rows[rows[id]];r.Cells[2].Value=status;r.Cells[3].Value=detail;r.Cells[2].Style.ForeColor=status=="PASS"?Color.DarkGreen:status=="FAIL"?Color.Firebrick:Color.DarkSlateGray;}
    bool Allowed(bool needFile){if(!permission.Checked){MessageBox.Show("Chỉ chạy khi có quyền kiểm thử.");return false;}if(needFile&&String.IsNullOrEmpty(file)){MessageBox.Show("Chọn PDF trước.");return false;}return true;}
    void Choose(){using(var d=new OpenFileDialog{Filter="PDF (*.pdf)|*.pdf",CheckFileExists=true,Multiselect=false})if(d.ShowDialog()==DialogResult.OK){ClosePreview();ResetFileTests();file=d.FileName;selected.Text="Đã chọn: "+Path.GetFileName(file);fixtureKind.SelectedIndex=0;UpdateContext();}}
    void ResetFileTests(){foreach(var id in new[]{"T02","T03","T04","T05","T07","T08","T09","A02","A03","A04"})Set(id,"CHƯA TEST","");}
    void Reset(){ClosePreview();file=null;selected.Text="Chưa chọn PDF";permission.Checked=false;foreach(var id in ids)Set(id,"CHƯA TEST","");machine.SelectedIndex=0;fixtureKind.SelectedIndex=0;UpdateContext();Baseline();}
    void Baseline(){bool ok=Fixture.Valid(Fixture.Make());Set("T01",ok?"PASS":"FAIL","Kiểm tra PDF mẫu tự tạo: header, xref, offset, EOF. Không phải parser/render PDF.js.");}
    void SaveFixture(){if(!Allowed(false))return;using(var d=new SaveFileDialog{Filter="PDF (*.pdf)|*.pdf",FileName="PDF_Diagnostic_Synthetic.pdf",OverwritePrompt=true})if(d.ShowDialog()==DialogResult.OK){if(File.Exists(d.FileName)){MessageBox.Show("Chọn tên mới để không ghi đè.");return;}using(var f=new FileStream(d.FileName,FileMode.CreateNew,FileAccess.Write,FileShare.None)){var b=Fixture.Make();f.Write(b,0,b.Length);}MessageBox.Show("Đã lưu PDF mẫu. Chính sách NASCA có thể tự áp dụng.");}}
    void Probe(){if(!Allowed(true))return;try{using(var f=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite)){}Set("T02","PASS","Mở handle thành công; chưa đọc nội dung, không chứng minh parser truy cập được.");}catch(Exception ex){Set("T02","FAIL",Error(ex));}}
    static string AdobePath(){foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})foreach(var hive in new[]{RegistryHive.LocalMachine,RegistryHive.CurrentUser})foreach(string n in new[]{"AcroRd32.exe","Acrobat.exe"})try{using(var h=RegistryKey.OpenBaseKey(hive,view))using(var k=h.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\"+n)){var p=k==null?null:k.GetValue(null) as string;if(!String.IsNullOrWhiteSpace(p)&&File.Exists(p.Trim('"')))return p.Trim('"');}}catch{}return null;}
    void Inventory(){
        if(!Allowed(false))return;
        var b=new StringBuilder("Windows: "+(Environment.Is64BitOperatingSystem?"x64":"x86")+"; App: "+(Environment.Is64BitProcess?"x64":"x86")+"; ");
        var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);int count=0;
        foreach(var view in new[]{RegistryView.Registry64,RegistryView.Registry32})foreach(var hive in new[]{RegistryHive.LocalMachine,RegistryHive.CurrentUser})foreach(string n in new[]{"AcroRd32.exe","Acrobat.exe"})try{
            using(var h=RegistryKey.OpenBaseKey(hive,view))using(var k=h.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\"+n)){
                string value=k==null?null:k.GetValue(null) as string;
                if(String.IsNullOrWhiteSpace(value))continue;string exe=value.Trim('"');
                if(!File.Exists(exe)||!seen.Add(exe))continue;count++;
                uint type;string arch=GetBinaryType(exe,out type)?(type==6?"x64":type==0?"x86":"type "+type):"không xác định";
                var info=FileVersionInfo.GetVersionInfo(exe);
                b.Append(n+" "+info.FileMajorPart+"."+info.FileMinorPart+"."+info.FileBuildPart+"."+info.FilePrivatePart+" ("+arch+"); ");
            }
        }catch(Exception ex){b.Append(Error(ex)+"; ");}
        b.Append("AcroPDF x64: "+Reg("AcroPDF.PDF.1",RegistryView.Registry64)+"; x86: "+Reg("AcroPDF.PDF.1",RegistryView.Registry32));
        Set("A01",count>0?"ĐÃ GHI":"CHƯA RÕ",b.ToString());
    }
    void OpenAdobe(){if(!Allowed(true))return;try{string exe=AdobePath();if(exe==null){Set("T03","CẦN XÁC NHẬN","Không tìm App Paths. Mở Adobe Reader từ Start menu, chọn PDF rồi ghi kết quả.");return;}Process.Start(new ProcessStartInfo(exe,"\""+file+"\""){UseShellExecute=false});Set("T03","CẦN XÁC NHẬN","Đã gửi yêu cầu mở Adobe; nhìn trang thực tế rồi ghi kết quả.");}catch(Exception ex){Set("T03","FAIL",Error(ex));}}
    static string Reg(string prog,RegistryView view){try{using(var h=RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot,view))using(var k=h.OpenSubKey(prog+@"\CLSID"))return k==null?"không thấy":Convert.ToString(k.GetValue(null));}catch(Exception ex){return Error(ex);}}
    void Placeholder(){preview.Controls.Clear();preview.Controls.Add(new Label{Dock=DockStyle.Fill,Text="Adobe ActiveX preview\n\nT04: khởi tạo control\nT05: mở PDF được phép\n\nKhông có ảnh chụp hoặc trích xuất dữ liệu.",TextAlign=ContentAlignment.MiddleCenter,ForeColor=Color.DimGray});}
    void StopWatch(bool interrupted){if(watchTimer.Enabled){watchTimer.Stop();watchClock.Stop();if(interrupted)Set("A04","DỪNG",timingLog+"Dừng trước đủ 10 giây.");}}
    void ClosePreview(){StopWatch(true);if(host!=null){var old=host;host=null;preview.Controls.Remove(old);old.Dispose();}Placeholder();}
    string HostState(){if(host==null)return "host=null";return "handle="+host.IsHandleCreated+", visible="+host.Visible+", size="+host.Width+"x"+host.Height+", disposed="+host.IsDisposed;}
    void Activate(){
        if(!Allowed(false))return;ClosePreview();
        Set("T05","CHƯA TEST","");Set("A02","CHƯA TEST","");Set("A03","CHƯA TEST","");Set("A04","CHƯA TEST","");
        string r="x64: "+Reg("AcroPDF.PDF.1",RegistryView.Registry64)+"; x86: "+Reg("AcroPDF.PDF.1",RegistryView.Registry32);
        try{
            Type t=Type.GetTypeFromProgID("AcroPDF.PDF.1",false)??Type.GetTypeFromProgID("AcroPDF.PDF",false);
            if(t==null){Set("T04","KHÔNG CÓ",r);return;}
            while(preview.Controls.Count>0)preview.Controls[0].Dispose();
            host=new PdfHost(t.GUID.ToString("B"));
            var init=(System.ComponentModel.ISupportInitialize)host;
            init.BeginInit();host.Dock=DockStyle.Fill;preview.Controls.Add(host);init.EndInit();
            host.Show();preview.PerformLayout();host.CreateControl();IntPtr handle=host.Handle;
            object ocx=host.ControlObject();if(ocx==null)throw new InvalidOperationException();
            Set("T04","PASS","Đã khởi tạo control. "+r);
            Set("A02",handle!=IntPtr.Zero && host.Visible && host.Width>0 && host.Height>0?"PASS":"FAIL",HostState()+"; chỉ là trạng thái vùng host, chưa xác nhận render.");
        }catch(Exception ex){Set("A02","FAIL",Error(ex));try{ClosePreview();}catch{}Set("T04","FAIL",Error(ex)+"; "+r);}
    }
    internal static string ReturnInfo(object value){if(value==null)return "null/void";if(value is bool)return "Boolean: "+value;if(value is int)return "Int32: "+value;if(value is short)return "Int16: "+value;return value.GetType().Name+" (không ghi nội dung)";}
    void Load(){
        if(!Allowed(true))return;if(host==null){MessageBox.Show("Thực hiện T04 trước.");return;}
        StopWatch(false);loadSummary="";timingLog="";nextMilestone=0;Set("A04","CHƯA TEST","");
        var call=Stopwatch.StartNew();
        try{
            if(!host.IsHandleCreated||!host.Visible||host.Width<=0||host.Height<=0){Set("A02","FAIL",HostState());Set("T05","FAIL","Host chưa sẵn sàng.");return;}
            object ret=host.LoadPdf(file);call.Stop();
            loadSummary="LoadFile: "+ReturnInfo(ret)+"; "+call.ElapsedMilliseconds+" ms";
            Set("A03",ret is bool && !(bool)ret?"FAIL":"ĐÃ TRẢ VỀ",loadSummary);
            if(ret is bool && !(bool)ret){Set("T05","FAIL",loadSummary);return;}
            Set("T05","CẦN XÁC NHẬN",loadSummary+"; đợi theo dõi 10 giây, rồi nhấn Xác nhận T05.");
            Set("A04","ĐANG THEO DÕI","0s: "+HostState());
            timingLog="0s: "+HostState()+"; ";watchClock.Restart();watchTimer.Start();
        }catch(Exception ex){call.Stop();loadSummary=Error(ex)+"; "+call.ElapsedMilliseconds+" ms";Set("A03","FAIL",loadSummary);Set("T05","FAIL",loadSummary);}
    }
    void WatchTick(){
        while(nextMilestone<milestones.Length && watchClock.Elapsed.TotalSeconds>=milestones[nextMilestone]){
            timingLog+=milestones[nextMilestone]+"s (thực "+watchClock.ElapsedMilliseconds+"ms): "+HostState()+"; ";nextMilestone++;
        }
        if(nextMilestone==milestones.Length){watchTimer.Stop();watchClock.Stop();Set("A04","ĐÃ GHI",timingLog+"Không tự xác định được trang có render hay không.");}
        else Set("A04","ĐANG THEO DÕI",timingLog);
    }
    void ConfirmView(){
        if(!Allowed(true))return;
        if(watchTimer.Enabled){MessageBox.Show("Đợi hết 10 giây trước khi xác nhận.");return;}
        if((string)grid.Rows[rows["T05"]].Cells[2].Value!="CẦN XÁC NHẬN" || host==null){MessageBox.Show("Chạy T04 rồi T05 trước và giữ preview mở.");return;}
        using(var d=new Form{Text="Xác nhận hiển thị T05",Width=510,Height=240,StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false}){
            var box=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.TopDown,WrapContents=false,Padding=new Padding(12)};d.Controls.Add(box);
            box.Controls.Add(new Label{Text="Sau 10 giây, bạn quan sát thấy gì?",AutoSize=true});
            var state=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,Width=435};
            state.Items.AddRange(new object[]{"Hiển thị đúng trang PDF","Vùng xám không nội dung","Vùng trắng không nội dung","Có toolbar nhưng không có trang","Adobe/NASCA báo lỗi","Hiện tượng khác"});state.SelectedIndex=-1;box.Controls.Add(state);
            var time=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,Width=435};
            time.Items.AddRange(new object[]{"Chưa xác định thời điểm","Trang hiện trong 1 giây","Trang hiện trong 3 giây","Trang hiện trong 5 giây","Trang hiện trong 10 giây"});time.SelectedIndex=0;box.Controls.Add(time);
            var ok=new Button{Text="Ghi kết quả",AutoSize=true};ok.Click+=(a,b)=>{if(state.SelectedIndex<0)return;d.DialogResult=DialogResult.OK;};box.Controls.Add(ok);
            if(d.ShowDialog(this)==DialogResult.OK)Set("T05",state.SelectedIndex==0?"PASS":"FAIL",loadSummary+"; quan sát: "+state.Text+(state.SelectedIndex==0?"; "+time.Text:""));
        }
    }
    void Com(){if(!Allowed(false))return;var b=new StringBuilder();bool found=false;foreach(var p in new[]{"AcroExch.App","AcroExch.AVDoc","AcroExch.PDDoc"}){string a=Reg(p,RegistryView.Registry64),c=Reg(p,RegistryView.Registry32);b.Append(p+": x64="+a+", x86="+c+"; ");if(a.StartsWith("{")||c.StartsWith("{"))found=true;}Set("T06",found?"ĐÃ ĐĂNG KÝ":"KHÔNG CÓ",b.ToString()+"Chưa xác nhận OLE hoạt động; Reader không hỗ trợ Acrobat OLE đầy đủ.");}
    void Manual(string id){
        if(id=="T05"){ConfirmView();return;}
        if(Array.IndexOf(new[]{"T03","T07","T08","T09","C01"},id)<0){MessageBox.Show("Dòng này có kết quả tự động.");return;}
        if(!Allowed(id!="C01"))return;
        if(id=="C01"){MessageBox.Show("Cần tài liệu API/SDK chính thức, quyền sử dụng và SDK từ nhà cung cấp. Bản này không tìm, nạp hoặc sử dụng các DLL riêng của NASCA.");Set(id,"CHƯA CÓ SDK","Chưa có tài liệu và SDK chính thức; không thể kiểm thử tích hợp.");return;}
        if((id=="T03"||id=="T05")&&(string)grid.Rows[rows[id]].Cells[2].Value!="CẦN XÁC NHẬN"){MessageBox.Show("Chạy phép thử trước khi xác nhận.");return;}
        string prompt=id=="T07"?"Trong Adobe Reader, dùng File > Save As, lưu bản mới theo quyền và chính sách hiện có. Thành công?":id=="T08"?"Trên bản mẫu được phép, dùng Comment của Adobe Reader, thêm chú thích rồi lưu qua giao diện Adobe. Thành công?":id=="T09"?"Mở lại bản Save As trong Adobe Reader, xác nhận nội dung/chú thích mong đợi. Thành công?":"Bạn nhìn thấy trang PDF đúng trong trình xem?";
        var result=MessageBox.Show(prompt+"\nYes=PASS; No=FAIL; Cancel=giữ nguyên.","Xác nhận thủ công",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
        if(result!=DialogResult.Cancel)Set(id,result==DialogResult.Yes?"PASS":"FAIL","Người dùng xác nhận thủ công qua giao diện Adobe.");
    }
    void Export(){using(var d=new SaveFileDialog{Filter="Text (*.txt)|*.txt",FileName="PDF_Diagnostic_v1.1_"+(Environment.Is64BitProcess?"x64":"x86")+".txt",OverwritePrompt=true})if(d.ShowDialog()==DialogResult.OK){if(File.Exists(d.FileName)){MessageBox.Show("Chọn tên mới để không ghi đè.");return;}var b=new StringBuilder("PDF Input Diagnostic v1.1\r\nApp: "+(Environment.Is64BitProcess?"x64":"x86")+"\r\nKhông chứa tên/đường dẫn/nội dung PDF.\r\n");foreach(var id in ids){var r=grid.Rows[rows[id]];b.AppendLine(id+" | "+r.Cells[1].Value+" | "+r.Cells[2].Value+" | "+r.Cells[3].Value);}using(var s=new FileStream(d.FileName,FileMode.CreateNew,FileAccess.Write,FileShare.None))using(var w=new StreamWriter(s,new UTF8Encoding(true)))w.Write(b.ToString());}}
}
