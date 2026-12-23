using System;
using System.IO;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace OfficeComRoundtrip {
    internal static class ExtraCom {
        static void Release(object x) { if(x != null && Marshal.IsComObject(x)) Marshal.ReleaseComObject(x); }
        static int Count(object items) {
            try { return Convert.ToInt32(((dynamic)items).Count); }
            finally { Release(items); }
        }
        static void Fault(Action<string> log, string stage, Exception e) {
            log("FAIL | " + stage + " — " + e.GetType().Name + " (0x" + e.HResult.ToString("X8") + ") " + e.Message);
            log("STOP | No alternate mechanism or security setting changes. If an output exists, verify manually.");
        }
        static object OpenWord(object app, object docs, string path) {
            dynamic a=app; int old=(int)a.AutomationSecurity;
            object opened=null;
            try {
                a.AutomationSecurity=3;
                opened=((dynamic)docs).Open(path, ReadOnly:true, AddToRecentFiles:false, ConfirmConversions:false);
                return opened;
            } finally {
                try { a.AutomationSecurity=old; } catch { if(opened!=null) CloseWord(ref opened); throw; }
            }
        }
        static void CloseWord(ref object doc) {
            if(doc==null)return;
            try { ((dynamic)doc).Close(0); } finally { Release(doc); doc=null; }
        }
        static string WordInfo(object doc) {
            return "Paragraphs="+Count(((dynamic)doc).Paragraphs)+"; Tables="+Count(((dynamic)doc).Tables)+"; Sections="+Count(((dynamic)doc).Sections);
        }
        internal static void RunWord(string source,string dest,Action<string> log) {
            string stage="D0 Word"; object app=null, docs=null, doc=null; bool owned=false;
            var timer=Stopwatch.StartNew();
            try {
                OfficeCom.Validate(source,dest);
                log("INFO | SOURCE: "+source+"; DEST: "+(dest??"(read only)"));
                Type t=Type.GetTypeFromProgID("Word.Application");
                if(t==null) throw new InvalidOperationException("Word desktop COM not registered.");
                object active=null;
                try { active=Marshal.GetActiveObject("Word.Application"); }
                catch(COMException e) { if(unchecked((uint)e.HResult)!=0x800401E3u) throw; }
                if(active!=null) { Release(active); throw new InvalidOperationException("Close Word after saving your work before testing."); }
                stage="D1 Word.Application"; app=Activator.CreateInstance(t); docs=((dynamic)app).Documents;
                if(Convert.ToInt32(((dynamic)docs).Count)!=0) throw new InvalidOperationException("Word already has open documents.");
                owned=true; log("PASS | D1 Word "+((dynamic)app).Version);
                stage="D2 Word Open";
                doc=OpenWord(app,docs,source);
                if(!Convert.ToBoolean(((dynamic)doc).ReadOnly)) throw new InvalidOperationException("Word did not open read-only.");
                log("PASS | D2 ReadOnly=True");
                stage="D3 Word structure"; string before=WordInfo(doc); log("PASS | D3 "+before);
                if(dest==null)return;
                stage="D4 Word SaveAs2"; OfficeCom.Validate(source,dest);
                int fmt=Convert.ToInt32(((dynamic)doc).SaveFormat);
                // Keep actual source format; reject unexpected or mismatched types.
                string ext=OfficeCom.Ext(source);
                if((ext==".doc" && fmt!=0) || (ext==".docx" && fmt!=12 && fmt!=16 && fmt!=24)) throw new InvalidOperationException("Unexpected Word SaveFormat: "+fmt);
                log("INFO | SaveFormat="+fmt);
                ((dynamic)doc).SaveAs2(dest,fmt,AddToRecentFiles:false);
                if(!File.Exists(dest))throw new IOException("Output not accessible.");
                log("PASS | D4 SaveAs2");
                stage="D5 Reopen"; CloseWord(ref doc); doc=OpenWord(app,docs,dest);
                log("PASS | D5 opened");
                stage="D6 Structure"; string after=WordInfo(doc);
                if(before!=after) throw new InvalidDataException("Structure changed. Before: "+before+"; After: "+after);
                log("PASS | D6 "+after+"; structural counts only.");
            } catch(Exception e) { Fault(log,stage,e); }
            finally {
                try { CloseWord(ref doc); } catch(Exception e){log("WARN | Word close: "+e.Message);}
                try { if(owned && Convert.ToInt32(((dynamic)docs).Count)==0)((dynamic)app).Quit(0); } catch(Exception e){log("WARN | Word quit: "+e.Message);}
                Release(docs); Release(app); log("INFO | elapsed "+timer.ElapsedMilliseconds+" ms");
            }
        }
        static string CadInfo(object doc) {
            return "ModelSpace="+Count(((dynamic)doc).ModelSpace)+"; Layers="+Count(((dynamic)doc).Layers)+"; Blocks="+Count(((dynamic)doc).Blocks);
        }
        internal static void RunCad(string source,string dest,Action<string> log) {
            string stage="D0 CADian"; object app=null, doc=null;
            try {
                OfficeCom.Validate(source,dest);
                log("INFO | Experimental CADian 2024, existing session only. SOURCE: "+source+"; DEST: "+(dest??"(read only)"));
                stage="D1 ICAD.Application";
                app=Marshal.GetActiveObject("ICAD.Application");
                log("PASS | D1 connected to ICAD.Application");
                stage="D2 ActiveDocument";
                doc=((dynamic)app).ActiveDocument;
                if(doc==null)throw new InvalidOperationException("Open the test drawing read-only in CADian first.");
                string fullname=Convert.ToString(((dynamic)doc).FullName);
                if(!String.Equals(Path.GetFullPath(fullname),Path.GetFullPath(source),StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Active CAD drawing is not the selected source. Open the exact test file read-only in CADian.");
                log("INFO | D2 manual open confirmed by active document path; COM Open not tested.");
                stage="D3 CAD structure"; string before=CadInfo(doc); log("PASS | D3 "+before);
                if(dest==null)return;
                stage="D4 CAD save";
                // Refuse if read-only is not verifiable, if drawing is dirty, or path changed.
                if(!Convert.ToBoolean(((dynamic)doc).ReadOnly))throw new InvalidOperationException("CADian drawing must be opened read-only.");
                if(!Convert.ToBoolean(((dynamic)doc).Saved))throw new InvalidOperationException("Drawing has unsaved changes; stop.");
                if(!String.Equals(Path.GetFullPath(Convert.ToString(((dynamic)doc).FullName)),Path.GetFullPath(source),StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Drawing path changed.");
                OfficeCom.Validate(source,dest);
                if(OfficeCom.Ext(source)==".dwg") {
                    log("INFO | SaveAs uses CADian default DWG version (may differ from source).");
                    ((dynamic)doc).SaveAs(dest);
                } else {
                    log("INFO | Export DXF (not byte-identical SaveAs).");
                    ((dynamic)doc).Export(dest,"dxf");
                }
                if(!File.Exists(dest))throw new IOException("Output not accessible at requested path.");
                log("PASS | D4 output exists; confirm format and geometry manually.");
                log("PENDING | D5/D6: close test drawing in CADian without saving source, open output read-only and Open / Read again; compare counts.");
            } catch(Exception e){Fault(log,stage,e);}
            finally { Release(doc);Release(app); } // Never quit user's CAD session.
        }
        internal static void RunPdf(string source,string dest,Action<string> log) {
            try {
                OfficeCom.Validate(source,dest);
                log("INFO | Adobe Reader only: no full OLE automation. D1/D3/D4/D5/D6 NOT SUPPORTED.");
                using(var proc=Process.Start(new ProcessStartInfo(source){UseShellExecute=true})) { }
                log("PENDING | D2 Windows PDF handler launch requested; confirm Adobe Reader displayed the file. This is not COM read.");
            } catch(Exception e){Fault(log,"PDF launch",e);}
        }
    }
}
