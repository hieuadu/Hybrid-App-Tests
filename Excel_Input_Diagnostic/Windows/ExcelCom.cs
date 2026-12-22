using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace HybridPortable;
internal static class ExcelCom {
    internal static Task<object> OnSta(Func<object> fn) {
        var tcs=new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread=new Thread(()=>{try {tcs.SetResult(fn());}catch(Exception e){tcs.SetException(e);}}){IsBackground=true};
        thread.SetApartmentState(ApartmentState.STA);thread.Start();return tcs.Task;
    }
    static void Release(object? o){if(o!=null&&Marshal.IsComObject(o))try{Marshal.FinalReleaseComObject(o);}catch{}}
    static object Create(){
        var t=Type.GetTypeFromProgID("Excel.Application");
        if(t==null)throw new InvalidOperationException("Microsoft Excel desktop COM chưa được đăng ký.");
        return Activator.CreateInstance(t)??throw new InvalidOperationException("Không tạo được Excel COM.");
    }
    static void Configure(dynamic app){
        app.AutomationSecurity=3; // force-disable macros, no change to system policy
        app.AskToUpdateLinks=false;
        app.DisplayAlerts=false;
        app.EnableEvents=false;
    }
    static object? Cell(object? raw,int r,int c){
        object? v=raw;
        if(raw is Array a && a.Rank==2)v=a.GetValue(a.GetLowerBound(0)+r,a.GetLowerBound(1)+c);
        if(v is string s)return s.Length>1024?s.Substring(0,1024)+"…":s;
        if(v is null||v is bool||v is double||v is int)return v;
        return Convert.ToString(v,System.Globalization.CultureInfo.InvariantCulture);
    }
    static void Add(List<object> log,string stage,string status,string detail)=>log.Add(new {stage,status,detail});
    static string Err(Exception e)=>e.GetType().Name+" (0x"+e.HResult.ToString("X8")+")"; // no file paths or cell contents in logs
    static void Finish(object? app,object? books,object? book){
        if(book!=null){try{((dynamic)book).Close(false);}catch{}Release(book);}
        Release(books);
        if(app!=null){try{((dynamic)app).Quit();}catch{}Release(app);}
    }
    internal static object Read(string path){
        var log=new List<object>();var sheets=new List<object>();
        object? app=null,books=null,book=null,collection=null;
        string stage="D1 Excel COM";
        try {
            app=Create();Configure((dynamic)app);
            Add(log,stage,"PASS","Excel "+Convert.ToString(((dynamic)app).Version));
            stage="D2 Mở file read-only";
            var ext=Path.GetExtension(path).ToLowerInvariant();
            if(ext!=".xlsx"&&ext!=".xls"&&ext!=".csv")throw new InvalidOperationException("Unsupported extension");
            books=((dynamic)app).Workbooks;
            // Do not update external links, edit Protected View, or bypass any access denial.
            book=((dynamic)books).Open(path,UpdateLinks:0,ReadOnly:true,IgnoreReadOnlyRecommended:true,AddToMru:false,Notify:false);
            if(!Convert.ToBoolean(((dynamic)book).ReadOnly))throw new InvalidOperationException("Workbook not read-only");
            Add(log,stage,"PASS",ext+" · opened read-only");
            stage="D3 Worksheet / UsedRange";
            collection=((dynamic)book).Worksheets;
            int n=Convert.ToInt32(((dynamic)collection).Count);
            if(n<1)throw new InvalidOperationException("No worksheet");
            for(int i=1;i<=Math.Min(n,10);i++){
                object? sheet=null,used=null,rows=null,cols=null,range=null;
                try{
                    sheet=((dynamic)collection).Item[i];
                    used=((dynamic)sheet).UsedRange;
                    rows=((dynamic)used).Rows;cols=((dynamic)used).Columns;
                    int nr=Convert.ToInt32(((dynamic)rows).Count),nc=Convert.ToInt32(((dynamic)cols).Count);
                    int sr=Convert.ToInt32(((dynamic)used).Row),sc=Convert.ToInt32(((dynamic)used).Column);
                    int pr=Math.Min(nr,5),pc=Math.Min(nc,10);
                    string Col(int x){string s="";while(x>0){x--;s=(char)('A'+x%26)+s;x/=26;}return s;}
                    range=((dynamic)sheet).Range[Col(sc)+sr+":"+Col(sc+pc-1)+(sr+pr-1)];
                    stage="D4 Value2 / Formula";
                    object? vals=((dynamic)range).Value2, formulas=((dynamic)range).Formula;
                    var values=new List<object?[]>();var fs=new List<object?[]>();
                    for(int r=0;r<pr;r++){var v=new object?[pc];var f=new object?[pc];for(int c=0;c<pc;c++){v[c]=Cell(vals,r,c);var x=Cell(formulas,r,c);f[c]=x is string a&&a.StartsWith("=")?a:null;}values.Add(v);fs.Add(f);}
                    sheets.Add(new {name=Convert.ToString(((dynamic)sheet).Name),rows=nr,cols=nc,startRow=sr,startCol=sc,values,formulas=fs});
                    stage="D3 Worksheet / UsedRange";
                }finally{Release(range);Release(cols);Release(rows);Release(used);Release(sheet);}
            }
            Add(log,"D3 Worksheet / UsedRange","PASS",n+" sheet; preview tối đa 10 sheet.");
            Add(log,"D4 Value2 / Formula","PASS","Đọc tối đa 5 dòng x 10 cột mỗi sheet.");
            Add(log,"D7 Format","PASS",ext+" qua Excel COM");
        }catch(Exception e){Add(log,stage,"FAIL",Err(e)+" — dừng nếu Excel hoặc IT từ chối.");}
        finally{Release(collection);Finish(app,books,book);}
        return new {log,sheets};
    }
    internal static object ExportSynthetic(string path){
        var log=new List<object>();object? app=null,books=null,book=null,sheets=null,sheet=null,range=null;
        string stage="D6 Tạo và lưu workbook giả lập";
        try{
            if(File.Exists(path))throw new IOException("File exists");
            app=Create();Configure((dynamic)app);books=((dynamic)app).Workbooks;
            book=((dynamic)books).Add();sheets=((dynamic)book).Worksheets;sheet=((dynamic)sheets).Item[1];
            range=((dynamic)sheet).Range["A1:B2"];((dynamic)range).Value2=new object[,]{{"Synthetic","Value"},{"Test",42}};
            Release(range);range=null;Release(sheet);sheet=null;Release(sheets);sheets=null;
            ((dynamic)book).SaveAs(path,51);((dynamic)book).Close(false);Release(book);book=null;
            Add(log,stage,"PASS","Saved synthetic XLSX");
            stage="D6 Mở lại và kiểm giá trị";
            book=((dynamic)books).Open(path,UpdateLinks:0,ReadOnly:true,AddToMru:false);
            sheets=((dynamic)book).Worksheets;sheet=((dynamic)sheets).Item[1];range=((dynamic)sheet).Range["B2"];
            if(Convert.ToDouble(((dynamic)range).Value2)!=42)throw new InvalidDataException("Roundtrip mismatch");
            Add(log,stage,"PASS","B2 = 42");
        }catch(Exception e){Add(log,stage,"FAIL",Err(e));}
        finally{Release(range);Release(sheet);Release(sheets);Finish(app,books,book);}
        return new {log};
    }
}
