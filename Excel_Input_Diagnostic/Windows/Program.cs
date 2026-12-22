using System;
using System.Windows.Forms;
using System.Drawing;
using Microsoft.Web.WebView2.WinForms;
namespace HybridPortable;
internal static class Program {
    internal const string Title = "Excel Input Diagnostic v1.1.0";
    [STAThread] static int Main() {
        AppDomain.CurrentDomain.AssemblyResolve += EmbeddedFiles.ResolveAssembly;
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        try { using var form = new MainForm(); Application.Run(form); return form.ExitCode; }
        catch(Exception e) { MessageBox.Show(e.ToString(),Title,MessageBoxButtons.OK,MessageBoxIcon.Error); return 1; }
    }
}
internal sealed class MainForm : Form {
    readonly WebView2 view = new() { Dock = DockStyle.Fill, AllowExternalDrop = false };
    readonly WebBridge bridge;
    public int ExitCode {get;private set;}
    public MainForm() {
        Text=Program.Title; ClientSize=new Size(1200,800); MinimumSize=new Size(760,520); StartPosition=FormStartPosition.CenterScreen;
        Controls.Add(view); bridge=new WebBridge(view,this);
        Shown+=async(_,__)=>{try{await bridge.StartAsync();}catch(Exception e){ExitCode=1;MessageBox.Show(e.ToString(),Text,MessageBoxButtons.OK,MessageBoxIcon.Error);Close();}};
        FormClosed+=(_,__)=>bridge.Dispose();
    }
}
