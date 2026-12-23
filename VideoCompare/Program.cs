using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace VideoCompare {
public class Clip {
 public string id {get;set;} public string name {get;set;} public string path {get;set;} public string codec {get;set;}
 public int width {get;set;} public int height {get;set;} public string rate {get;set;} public double fps {get;set;} public double duration {get;set;} public int frames {get;set;} public bool cfr {get;set;}
}
public class Settings {
 public string[] ids {get;set;} public string[] names {get;set;} public int rows {get;set;} public int cols {get;set;} public int gap {get;set;} public int border {get;set;} public string bg {get;set;} public string borderColor {get;set;} public string text {get;set;} public int font {get;set;} public bool labels {get;set;} public int percent {get;set;} public string rate {get;set;} public string quality {get;set;} public int frame {get;set;}
}
public static class Engine {
 public static string Num(double d) => d.ToString("0.#########",CultureInfo.InvariantCulture);
 public static double Parse(string s) => double.Parse(s,CultureInfo.InvariantCulture);
 public static double Rate(string s) {var a=s.Split('/');return Parse(a[0])/(a.Length==2?Parse(a[1]):1);}
 public static string Quote(string s) => "\""+Regex.Replace(Regex.Replace(s,@"(\\*)""","$1$1\\\""),@"(\\+)$","$1$1")+"\"";
 public static string Args(IEnumerable<string> a) => string.Join(" ",a.Select(Quote));
 public static string Color(string s) {if(!Regex.IsMatch(s??"", "^#[0-9a-fA-F]{6}$"))throw new Exception("Invalid color"); return "0x"+s.Substring(1);}
 public static int Even(double x) => Math.Max(2,(int)Math.Round(x/2,MidpointRounding.AwayFromZero)*2);
 public static void Validate(Clip[] clips,Settings s) {
 if(clips.Length<1||clips.Length>9||s.rows<1||s.cols<1||s.rows*s.cols>9||s.rows*s.cols<clips.Length)throw new Exception("Layout must have enough cells (maximum 9).");
 if(s.gap<0||s.gap>100||s.border<0||s.border>30||s.font<10||s.font>100||s.names==null||s.names.Length!=clips.Length)throw new Exception("Invalid layout settings.");
 var a=clips[0]; if(clips.Any(c=>!c.cfr||c.width!=a.width||c.height!=a.height||Math.Abs(c.fps-a.fps)>0.00001||c.frames!=a.frames))throw new Exception("Different resolution, frame count, FPS, or variable frame rate. No automatic crop or time conversion. Use matching CFR clips.");
 Color(s.bg);Color(s.borderColor);Color(s.text);
 }
 public static int[] Size(Clip c,Settings s) {int w=c.width+2*s.border,h=c.height+2*s.border+(s.labels?s.font+12:0);return new[]{s.cols*w+(s.cols-1)*s.gap,s.rows*h+(s.rows-1)*s.gap};}
 public static int[] OutputSize(Clip c,Settings s,bool preview) {var a=Size(c,s);double scale=preview?Math.Min(1,Math.Min(1280.0/a[0],720.0/a[1])):s.percent/100.0; return new[]{Even(a[0]*scale),Even(a[1]*scale)};}
 public static List<string> Compose(Clip[] clips, Settings s,string dir,string output,bool preview,bool image) {
 Validate(clips,s);var a=clips[0]; int cw=a.width+2*s.border,ch=a.height+2*s.border+(s.labels?s.font+12:0);var full=Size(a,s);var size=OutputSize(a,s,preview);
 if(size[0]>8192||size[1]>8192)throw new Exception("Output exceeds 8192 pixels per side. Choose a smaller scale.");
 var args=new List<string>{"-hide_banner","-loglevel","error","-nostdin","-y","-filter_complex_threads","1"};
 foreach(var c in clips)args.AddRange(new[]{"-noautorotate","-i",c.path});
 var f=new List<string>();var pos=new List<string>();
 for(int i=0;i<clips.Length;i++){
  string chain="["+i+":v:0]settb=expr=1/("+a.rate+"),setpts=N,setsar=1,format=yuv444p,pad="+cw+":"+(a.height+2*s.border)+":"+s.border+":"+s.border+":color="+Color(s.borderColor);
  if(s.labels){File.WriteAllText(Path.Combine(dir,"label"+i+".txt"),(s.names[i]??"").Replace("\r"," ").Replace("\n"," "),new UTF8Encoding(false));chain+=",pad="+cw+":"+ch+":0:"+(s.font+12)+":color="+Color(s.bg)+",drawtext=fontfile=font.ttf:textfile=label"+i+".txt:expansion=none:fontsize="+s.font+":fontcolor="+Color(s.text)+":x=(w-tw)/2:y=4";}
  f.Add(chain+"[v"+i+"]");pos.Add((i%s.cols*(cw+s.gap))+"_"+(i/s.cols*(ch+s.gap)));
 }
 string input;
 if(clips.Length==1)input="[v0]";else{f.Add(string.Concat(Enumerable.Range(0,clips.Length).Select(i=>"[v"+i+"]"))+"xstack=inputs="+clips.Length+":layout="+string.Join("|",pos)+":fill="+Color(s.bg)+":shortest=1[stack]");input="[stack]";}
 string tail=input+"pad="+full[0]+":"+full[1]+":0:0:color="+Color(s.bg);
 if(image)tail+=",select=eq(n\\,"+Math.Max(0,Math.Min(a.frames-1,s.frame))+")";
 tail+=",scale="+size[0]+":"+size[1]+":flags=lanczos,setsar=1";
 if(!image){var rate=preview?a.rate:(string.IsNullOrWhiteSpace(s.rate)?a.rate:s.rate);double fps=Rate(rate);if(fps<1||fps>120||double.IsNaN(fps))throw new Exception("FPS must be between 1 and 120.");tail+=",fps="+rate;}
 f.Add(tail+"[out]");args.AddRange(new[]{"-filter_complex",string.Join(";",f),"-map","[out]","-an","-sn","-dn"});
 if(image)args.AddRange(new[]{"-frames:v","1","-c:v","png","-threads","1","-update","1"});
 else if(preview)args.AddRange(new[]{"-c:v","libvpx","-crf","17","-b:v","0","-deadline","realtime","-cpu-used","5","-pix_fmt","yuv420p"});
 else args.AddRange(new[]{"-c:v","libx264","-preset","fast","-crf",s.quality=="High"?"17":s.quality=="Low"?"30":"23","-pix_fmt","yuv420p","-movflags","+faststart"});
 args.AddRange(new[]{"-progress","pipe:1","-nostats",output});return args;
 }
}
public class MainForm:Form {
 readonly WebView2 web=new WebView2(); readonly JavaScriptSerializer json=new JavaScriptSerializer{MaxJsonLength=int.MaxValue};
 readonly Dictionary<string,Clip> clips=new Dictionary<string,Clip>(); readonly string root=AppDomain.CurrentDomain.BaseDirectory;
 readonly string cache=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"VideoCompare","Sessions",Guid.NewGuid().ToString("N"));
 string ffmpeg,ffprobe,previewPath; int previewFrames; bool busy; Process running; readonly object gate=new object(); bool cancelled;
 public MainForm(){Text="Video Compare v1.0";Width=1280;Height=820;MinimumSize=new System.Drawing.Size(840,560);
 var drop=new Label{Text="Drop MP4 / WebM / AVI / MOV files here",Dock=DockStyle.Top,Height=27,TextAlign=System.Drawing.ContentAlignment.MiddleCenter,BackColor=System.Drawing.Color.AliceBlue,AllowDrop=true};
 drop.DragEnter+=(o,e)=>{if(!busy&&e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};drop.DragDrop+=async(o,e)=>await Guard(async()=>await Add((string[])e.Data.GetData(DataFormats.FileDrop)));
 web.Dock=DockStyle.Fill; Controls.Add(web);Controls.Add(drop);Shown+=async(o,e)=>await Init();FormClosing+=(o,e)=>{Cancel();};FormClosed+=(o,e)=>{web.Dispose();try{Directory.Delete(cache,true);}catch{}};
 }
 string Find(string name){foreach(var p in new[]{Path.Combine(root,"ffmpeg",name+".exe"),Path.Combine(root,name+".exe")})if(File.Exists(p))return p;throw new Exception("Missing "+name+".exe. Place the approved FFmpeg binaries in the ffmpeg folder next to the application.");}
 async Task Init(){try{Directory.CreateDirectory(cache);foreach(var f in Directory.GetFiles(Path.Combine(root,"web")))File.Copy(f,Path.Combine(cache,Path.GetFileName(f)),true);
 var env=await CoreWebView2Environment.CreateAsync(null,Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"VideoCompare","WebView2"));
 await web.EnsureCoreWebView2Async(env);var core=web.CoreWebView2;core.Settings.AreDevToolsEnabled=false;core.Settings.AreDefaultContextMenusEnabled=false;core.Settings.IsWebMessageEnabled=true;
 core.SetVirtualHostNameToFolderMapping("video-compare.local",cache,CoreWebView2HostResourceAccessKind.DenyCors);core.NavigationStarting+=(o,e)=>{if(!e.Uri.StartsWith("https://video-compare.local/",StringComparison.Ordinal))e.Cancel=true;};
 core.NewWindowRequested+=(o,e)=>e.Handled=true;core.AddWebResourceRequestedFilter("*",CoreWebView2WebResourceContext.All);core.WebResourceRequested+=(o,e)=>{if(!e.Request.Uri.StartsWith("https://video-compare.local/",StringComparison.Ordinal))e.Response=env.CreateWebResourceResponse(null,403,"Blocked","");};
 core.WebMessageReceived+=async(o,e)=>{if(e.Source!="https://video-compare.local/index.html")return;try{var m=json.Deserialize<Dictionary<string,object>>(e.WebMessageAsJson);string cmd=(string)m["cmd"];if(cmd=="cancel"){Cancel();return;}await Guard(()=>Handle(cmd,m));}catch(Exception ex){Send(new{type="error",message=ex.Message});}};
 core.Navigate("https://video-compare.local/index.html");
 }catch(Exception ex){MessageBox.Show(ex.Message,"Video Compare startup error");}}
 void Send(object obj){if(IsDisposed)return; if(InvokeRequired){BeginInvoke(new Action(()=>Send(obj)));return;}web.CoreWebView2?.PostWebMessageAsJson(json.Serialize(obj));}
 async Task Guard(Func<Task> action){if(busy){Send(new{type="error",message="Another operation is running."});return;}busy=true;cancelled=false;Send(new{type="busy",value=true});try{await action();}catch(Exception ex){Send(new{type="error",message=cancelled?"Operation cancelled.":ex.Message});}finally{busy=false;Send(new{type="busy",value=false});}}
 void Cancel(){lock(gate){cancelled=true;try{if(running!=null&&!running.HasExited)running.Kill();}catch{}}}
 async Task<string> Run(string exe,IEnumerable<string> args,double duration=0){return await Task.Run(()=>{var output=new StringBuilder();var err=new StringBuilder();using(var p=new Process()){p.StartInfo=new ProcessStartInfo(exe,Engine.Args(args)){WorkingDirectory=cache,UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
 p.OutputDataReceived+=(o,e)=>{if(e.Data==null)return;if(duration>0){if(e.Data.StartsWith("out_time_us=")&&long.TryParse(e.Data.Substring(12),out long us))Send(new{type="progress",value=Math.Min(99,Math.Max(0,us/1000000.0/duration*100))});}else output.AppendLine(e.Data);};
 p.ErrorDataReceived+=(o,e)=>{if(e.Data!=null&&err.Length<100000)err.AppendLine(e.Data);};
 lock(gate){if(cancelled)throw new Exception("Cancelled");p.Start();running=p;}try{p.BeginOutputReadLine();p.BeginErrorReadLine();p.WaitForExit();if(cancelled)throw new Exception("Cancelled");if(p.ExitCode!=0)throw new Exception(Path.GetFileName(exe)+": "+err.ToString().Trim());return output.ToString();}finally{lock(gate){running=null;}}}});}
 async Task<Clip> Probe(string path){ffprobe=Find("ffprobe");ffmpeg=Find("ffmpeg");
 var raw=await Run(ffprobe,new[]{"-v","error","-select_streams","v:0","-show_streams","-show_format","-of","json",path});var d=json.Deserialize<Dictionary<string,object>>(raw);var arr=((System.Collections.IEnumerable)d["streams"]).Cast<object>().ToArray();if(arr.Length==0)throw new Exception("No video stream: "+Path.GetFileName(path));var v=(Dictionary<string,object>)arr[0];string rate=Convert.ToString(v["avg_frame_rate"],CultureInfo.InvariantCulture); double fps=Engine.Rate(rate);
 if(fps<=0||fps>120||double.IsNaN(fps)||double.IsInfinity(fps))throw new Exception("Unsupported FPS: "+rate);
 // Decode timestamps to validate CFR, not just stream metadata.
 var times=await Run(ffprobe,new[]{"-v","error","-select_streams","v:0","-show_entries","frame=best_effort_timestamp_time","-of","csv=p=0",path});
 var ts=new List<double>();foreach(var line in times.Split('\n')){var token=line.Trim().Split(',')[0];if(double.TryParse(token,NumberStyles.Float,CultureInfo.InvariantCulture,out double t))ts.Add(t);}
 if(ts.Count==0)throw new Exception("No decoded frames: "+path);bool cfr=true;for(int i=0;i<ts.Count;i++)if(Math.Abs(ts[i]-ts[0]-i/fps)>0.002){cfr=false;break;}
 // Reject rotated or non-square pixel inputs rather than silently distort.
 if(v.ContainsKey("sample_aspect_ratio")&&Convert.ToString(v["sample_aspect_ratio"])!="1:1"&&Convert.ToString(v["sample_aspect_ratio"])!="N/A")throw new Exception("Non-square pixels are unsupported in v1.0.");
 if(v.ContainsKey("side_data_list")){foreach(var item in (System.Collections.IEnumerable)v["side_data_list"]){var sd=(Dictionary<string,object>)item;if(sd.ContainsKey("rotation")&&Convert.ToInt32(sd["rotation"])%360!=0)throw new Exception("Rotated video metadata is unsupported in v1.0.");}}
 return new Clip{id=Guid.NewGuid().ToString("N"),name=Path.GetFileName(path),path=path,codec=Convert.ToString(v["codec_name"]),width=Convert.ToInt32(v["width"]),height=Convert.ToInt32(v["height"]),rate=rate,fps=fps,frames=ts.Count,duration=ts.Count/fps,cfr=cfr};}
 object Public(Clip c)=>new{c.id,c.name,c.codec,c.width,c.height,c.rate,c.fps,c.frames,c.duration,c.cfr};
 async Task Add(string[] paths,string replace=null){if(paths.Length+(replace==null?clips.Count:clips.Count-1)>9)throw new Exception("Maximum 9 videos.");var added=new List<Clip>();foreach(var p in paths){if(!new[]{".mp4",".webm",".avi",".mov"}.Contains(Path.GetExtension(p).ToLowerInvariant()))throw new Exception("Unsupported file extension: "+p);Send(new{type="note",message="Reading frames: "+Path.GetFileName(p)});added.Add(await Probe(Path.GetFullPath(p)));}if(replace!=null)clips.Remove(replace);foreach(var c in added)clips.Add(c.id,c);Send(new{type="added",items=added.Select(Public).ToArray(),replace});}
 async Task Handle(string cmd,Dictionary<string,object> m){
 if(cmd=="ready"){try{ffmpeg=Find("ffmpeg");ffprobe=Find("ffprobe");var version=await Run(ffmpeg,new[]{"-version"});Send(new{type="note",message=version.Split('\n')[0]});}catch(Exception ex){Send(new{type="error",message=ex.Message});}return;}
 if(cmd=="add"||cmd=="replace"){using(var d=new OpenFileDialog{Filter="Video files|*.mp4;*.webm;*.avi;*.mov",Multiselect=cmd=="add"})if(d.ShowDialog(this)==DialogResult.OK)await Add(d.FileNames,cmd=="replace"?(string)m["id"]:null);return;}
 if(cmd=="remove"){clips.Remove((string)m["id"]);return;}
 if(cmd=="frame"){if(previewPath==null)throw new Exception("Build preview first.");int n=Math.Max(0,Math.Min(previewFrames-1,Convert.ToInt32(m["frame"])));string png="frame_"+Guid.NewGuid().ToString("N")+".png";foreach(var f in Directory.GetFiles(cache,"frame_*.png"))try{File.Delete(f);}catch{}
 await Run(ffmpeg,new[]{"-v","error","-y","-i",previewPath,"-vf","select=eq(n\\,"+n+")","-frames:v","1","-threads","1","-update","1",Path.Combine(cache,png)});if(!File.Exists(Path.Combine(cache,png)))throw new Exception("Frame not decoded.");Send(new{type="frame",url="https://video-compare.local/"+png,frame=n});return;}
 if(cmd!="preview"&&cmd!="image"&&cmd!="export")return;
 var s=json.ConvertToType<Settings>(m["settings"]);if(s.ids==null||s.ids.Distinct().Count()!=s.ids.Length)throw new Exception("Invalid video selection.");var list=s.ids.Select(id=>clips[id]).ToArray();Engine.Validate(list,s);if(!new[]{25,50,75,100}.Contains(s.percent))throw new Exception("Invalid scale.");
 if(s.labels)File.Copy(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts),"segoeui.ttf"),Path.Combine(cache,"font.ttf"),true);
 if(cmd=="preview"){var p=Path.Combine(cache,"preview_"+Guid.NewGuid().ToString("N")+".webm");try{await Run(ffmpeg,Engine.Compose(list,s,cache,p,true,false),list[0].duration);var info=await Probe(p);if(info.frames!=list[0].frames)throw new Exception("Preview frame count mismatch.");previewPath=p;previewFrames=info.frames;Send(new{type="preview",url="https://video-compare.local/"+Path.GetFileName(p),frames=info.frames,fps=list[0].fps,duration=list[0].duration});}catch{try{File.Delete(p);}catch{}throw;}return;}
 bool img=cmd=="image";using(var d=new SaveFileDialog{Filter=img?"PNG image|*.png":"MP4 video|*.mp4",DefaultExt=img?"png":"mp4",AddExtension=true,OverwritePrompt=true,FileName=img?"Comparison.png":"Comparison.mp4"}){if(d.ShowDialog(this)!=DialogResult.OK)return;string dest=d.FileName;if(list.Any(c=>string.Equals(c.path,dest,StringComparison.OrdinalIgnoreCase)))throw new Exception("Cannot overwrite an input video.");
 string temp=Path.Combine(Path.GetDirectoryName(dest),".VideoCompare_"+Guid.NewGuid().ToString("N")+(img?".png":".mp4"));
 try{await Run(ffmpeg,Engine.Compose(list,s,cache,temp,false,img),list[0].duration);if(!File.Exists(temp)||new FileInfo(temp).Length==0)throw new Exception("Output empty.");var info=await Run(ffprobe,new[]{"-v","error","-show_streams","-show_format","-of","json",temp});var parsed=json.Deserialize<Dictionary<string,object>>(info);var streams=((System.Collections.IEnumerable)parsed["streams"]).Cast<object>().ToArray();var stream=(Dictionary<string,object>)streams[0];var size=Engine.OutputSize(list[0],s,false);if(Convert.ToInt32(stream["width"])!=size[0]||Convert.ToInt32(stream["height"])!=size[1]||streams.Length!=1||Convert.ToString(stream["codec_name"])!=(img?"png":"h264"))throw new Exception("FFprobe output verification failed.");
 if(!img){var fps=Engine.Rate(string.IsNullOrWhiteSpace(s.rate)?list[0].rate:s.rate);if(stream.ContainsKey("nb_frames") && Math.Abs(fps-list[0].fps)<0.00001 && Convert.ToInt32(stream["nb_frames"])!=list[0].frames)throw new Exception("FFprobe frame count mismatch.");if(Math.Abs(Engine.Rate(Convert.ToString(stream["avg_frame_rate"]))-fps)>0.001||Math.Abs(Engine.Parse(Convert.ToString(stream["duration"],CultureInfo.InvariantCulture))-list[0].duration)>1/fps+0.003)throw new Exception("FFprobe FPS/duration mismatch.");}
 if(cancelled)throw new Exception("Cancelled");if(File.Exists(dest))File.Replace(temp,dest,null);else File.Move(temp,dest);Send(new{type="done",message="Verified output: "+size[0]+" × "+size[1]+" — "+Path.GetFileName(dest)});
 }finally{if(File.Exists(temp))File.Delete(temp);}}}
 [STAThread]public static void Main(){Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);Application.Run(new MainForm());}
}
}
