using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace HybridPortable;

// Cầu nối WebView2 tái sử dụng từ CAD 2D & 3D Viewer v2.2.3: chọn file native, đọc theo khối, lưu qua file tạm rồi đổi tên.
internal sealed class WebBridge : IDisposable
{
    private const string Origin = "https://excel-diagnostic.test/"; // same origin as CAD
    private const string Page = Origin + "index.html";
    private readonly WebView2 view;
    private readonly Form owner;
    private string? selectedPath, selectedToken;
    private readonly JavaScriptSerializer json = new() { MaxJsonLength = 4194304, RecursionLimit = 8 };
    private readonly TaskCompletionSource<bool> ready = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private NativeFileRead? input;
    private string? inputToken;
    private bool disposed;

    public bool IsReady { get; private set; }
    public string RuntimeVersion { get; private set; } = "";

    public WebBridge(WebView2 view, Form owner)
    {
        this.view = view;
        this.owner = owner;
    }

    public async Task StartAsync()
    {
        CoreWebView2Environment.SetLoaderDllFolderPath(EmbeddedFiles.PrepareLoader());
        try
        {
            var options = new CoreWebView2EnvironmentOptions("--disable-background-networking --disable-component-update");
            var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(EmbeddedFiles.UserFolder, "WebView2"), options);
            await view.EnsureCoreWebView2Async(env);
            RuntimeVersion = env.BrowserVersionString;
            var core = view.CoreWebView2;
            core.Settings.AreHostObjectsAllowed = false;
            core.Settings.IsWebMessageEnabled = true;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All, CoreWebView2WebResourceRequestSourceKinds.All);
            core.WebResourceRequested += (_, e) => ServeRequest(env, e);
            core.NavigationStarting += (_, e) => e.Cancel = !string.Equals(e.Uri, Page, StringComparison.Ordinal);
            core.FrameNavigationStarting += (_, e) => e.Cancel = true;
            core.NewWindowRequested += (_, e) => e.Handled = true;
            core.DownloadStarting += (_, e) => e.Cancel = true;
            core.PermissionRequested += (_, e) => e.State = CoreWebView2PermissionState.Deny;
            core.NavigationCompleted += (_, e) =>
            {
                if (!e.IsSuccess) ready.TrySetException(new InvalidOperationException("WebView2 navigation: " + e.WebErrorStatus));
            };
            core.ProcessFailed += (_, e) =>
            {
                IsReady = false;
                var error = "WebView2 gặp lỗi: " + e.ProcessFailedKind;
                if (!ready.TrySetException(new InvalidOperationException(error)) && !owner.IsDisposed)
                    MessageBox.Show(owner, error, owner.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            };
            core.WebMessageReceived += OnWebMessage;
            core.Navigate(Page);
            if (await Task.WhenAny(ready.Task, Task.Delay(TimeSpan.FromSeconds(45))) != ready.Task)
                throw new TimeoutException("Giao diện chưa khởi động trong WebView2.");
            await ready.Task;
            IsReady = true;
        }
        catch (WebView2RuntimeNotFoundException error)
        {
            throw new InvalidOperationException("Không tìm thấy Microsoft Edge WebView2 Runtime. Hãy liên hệ IT để cài Runtime.", error);
        }
    }

    private void ServeRequest(CoreWebView2Environment environment, CoreWebView2WebResourceRequestedEventArgs e)
    {
        var url = e.Request.Uri;
        // Worker LibreDWG chạy từ blob do Chromium quản lý.
        if (url.StartsWith("blob:" + Origin, StringComparison.Ordinal) || url.StartsWith("data:", StringComparison.Ordinal))
            return;
        if (e.Request.Method == "GET" && url == Page)
        {
            e.Response = environment.CreateWebResourceResponse(EmbeddedFiles.Open("web.index.html"),
                200, "OK", "Content-Type: text/html; charset=utf-8\r\nCache-Control: no-store");
            return;
        }
        // Không có tài nguyên mạng: mọi yêu cầu khác bị từ chối.
        e.Response = environment.CreateWebResourceResponse(null, 404, "Not Found", "");
    }

    private void Post(object payload)
    {
        if (!disposed && IsReady) view.CoreWebView2.PostWebMessageAsJson(json.Serialize(payload));
    }


    private object? Pick()
    {
        using var picker = new OpenFileDialog {
            Title="Chọn file Excel kiểm thử", Filter="Excel / CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv",
            CheckFileExists=true, CheckPathExists=true, Multiselect=false, RestoreDirectory=true,
            DereferenceLinks=true, ValidateNames=true };
        if(picker.ShowDialog(owner)!=DialogResult.OK)return null;
        ReleaseRead();
        selectedPath=Path.GetFullPath(picker.FileName);
        selectedToken=Guid.NewGuid().ToString("N");
        return new {name=Path.GetFileName(selectedPath),token=selectedToken};
    }

    private string RequirePath(string token) {
        if(selectedPath==null||token!=selectedToken)throw new InvalidOperationException("Token file không hợp lệ.");
        return selectedPath;
    }
    private object BeginRead(string token) {
        var path=RequirePath(token);
        ReleaseRead();
        if(new FileInfo(path).Length>NativeProbe.Limit)throw new IOException("File > 32 MiB.");
        input=new NativeFileRead(path,true); // chính class của CAD v1.0.2
        inputToken=token;
        if(input.Length>NativeProbe.Limit){ReleaseRead();throw new IOException("File > 32 MiB.");}
        return new {length=input.Length,chunkSize=NativeFileRead.ChunkSize};
    }
    private NativeFileRead RequireInput(string token) {
        if(input==null||inputToken!=token)throw new InvalidOperationException("Phiên đọc không còn hiệu lực.");
        return input;
    }
    private void ReleaseRead() {input?.Dispose();input=null;inputToken=null;}
    private bool SaveReport(string text) {
        if(text.Length>256000)throw new InvalidOperationException("Báo cáo quá dài.");
        using var dialog=new SaveFileDialog {
            Title="Lưu nhật ký kiểm thử",FileName="Excel_Diagnostic_Report.txt",Filter="Text (*.txt)|*.txt",
            DefaultExt="txt",AddExtension=true,OverwritePrompt=true,RestoreDirectory=true };
        if(dialog.ShowDialog(owner)!=DialogResult.OK)return false;
        string dest=Path.GetFullPath(dialog.FileName);
        if(!string.Equals(Path.GetExtension(dest),".txt",StringComparison.OrdinalIgnoreCase)||
           string.Equals(dest,selectedPath,StringComparison.OrdinalIgnoreCase))
            throw new IOException("Chỉ lưu báo cáo TXT vào file khác.");
        using var save=new NativeSave(dest);
        save.Write(Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(text)));
        save.Complete();
        return true;
    }
    private async void OnWebMessage(object? sender, CoreWebView2WebMessageReceivedEventArgs args) {
        if(!string.Equals(args.Source,Page,StringComparison.Ordinal)||!string.Equals(view.CoreWebView2.Source,Page,StringComparison.Ordinal))return;
        string request="",kind="";
        try{
            if(args.WebMessageAsJson.Length>4*1024*1024)throw new InvalidDataException("Thông điệp quá dài.");
            var message=json.Deserialize<Dictionary<string,object>>(args.WebMessageAsJson);
            string Read(string key)=>message.TryGetValue(key,out var value)?value as string??"":"";
            kind=Read("kind");request=Read("request");
            if(kind=="ready"){ready.TrySetResult(true);return;}
            if(!IsReady)return;
            object? value=null;
            switch(kind){
                case "info": value=new {runtime=RuntimeVersion,os=Environment.OSVersion.ToString(),clr=Environment.Version.ToString(),x64=Environment.Is64BitProcess};break;
                case "open": value=Pick();break;
                case "comRead":
                    var comPath=RequirePath(Read("token"));
                    if (MessageBox.Show(owner,"Chỉ tiếp tục nếu IT cho phép Excel COM đọc và hiển thị dữ liệu file này trong app. Không tự giải mã DRM. Bạn đã được phép?",owner.Text,MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes) {value=null;break;}
                    value=await ExcelCom.OnSta(()=>ExcelCom.Read(comPath));break;
                case "comExport":
                    using(var dlg=new SaveFileDialog {Title="Xuất dữ liệu GIẢ LẬP bằng Excel COM",Filter="Excel (*.xlsx)|*.xlsx",FileName="Diagnostic_Synthetic.xlsx",AddExtension=true,DefaultExt="xlsx",OverwritePrompt=true,RestoreDirectory=true}) {
                        if(dlg.ShowDialog(owner)!=DialogResult.OK){value=null;break;}
                        string target=Path.GetFullPath(dlg.FileName);
                        if(File.Exists(target)||!string.Equals(Path.GetExtension(target),".xlsx",StringComparison.OrdinalIgnoreCase))throw new IOException("Chọn file XLSX mới, không ghi đè file có sẵn.");
                        value=await ExcelCom.OnSta(()=>ExcelCom.ExportSynthetic(target));
                    }break;
                case "probe":
                    var file=RequirePath(Read("token"));
                    value=await Task.Run(()=>NativeProbe.Inspect(NativeProbe.ReadBounded(file)));break;
                case "readBegin": value=BeginRead(Read("token"));break;
                case "readChunk": value=await RequireInput(Read("token")).ReadChunkAsync();break;
                case "readEnd":
                    var r=RequireInput(Read("token"));
                    value=new {length=r.Length,sha256=r.FinishSha256(),zipStatus=r.ZipStatus,zipDetail=r.ZipDetail};break;
                case "release": if(Read("token")==inputToken)ReleaseRead(); break;
                case "copy":
                    if(Read("text").Length>256000)throw new InvalidOperationException("Báo cáo quá dài.");
                    Clipboard.SetText(Read("text"));value=true;break;
                case "saveReport":value=SaveReport(Read("text"));break;
                default:throw new InvalidOperationException("Lệnh không hỗ trợ.");
            }
            Post(new {kind="reply",request,value});
        } catch(Exception e){
            if(request.Length!=0)Post(new {kind="reply",request,error=e.GetType().Name+": "+e.Message});
            else Post(new {kind="error",message=e.GetType().Name+": "+e.Message});
        }
    }
    public void Dispose(){disposed=true;ReleaseRead();selectedPath=null;selectedToken=null;}
}
