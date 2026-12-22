"use strict";
(()=>{
 const $=id=>document.getElementById(id), native=window.chrome?.webview, pending=new Map();
 let seq=0,busy=false,entries=[],context=[],shown=false;
 const fmt=e=>String(e?.message||e); const text=v=>String(v??"");
 function request(kind,data={},timeout=30000){
   if(!native)return Promise.reject(Error("Không có WebView2 native."));
   return new Promise((resolve,reject)=>{
     const id=String(++seq);const timer=setTimeout(()=>{pending.delete(id);reject(Error(kind+": Windows không phản hồi."));},timeout);
     pending.set(id,{resolve,reject,timer});try{native.postMessage({kind,request:id,...data});}
     catch(e){clearTimeout(timer);pending.delete(id);reject(e);}
   });
 }
 if(native)native.addEventListener("message",({data})=>{
   if(data.kind==="reply"){const p=pending.get(data.request);if(!p)return;clearTimeout(p.timer);pending.delete(data.request);
     data.error?p.reject(Error(data.error)):p.resolve(data.value);}
   else if(data.kind==="error")add("Native host","FAIL",data.message);
 });
 function updateReport(){
   const counts=["PASS","FAIL","SKIP"].map(k=>k+" "+entries.filter(e=>e.status===k).length).join("  ·  ");
   $("counts").textContent=counts;
   $("report").value=["Excel Input Diagnostic v1.1.0",...context,counts,...entries.map(e=>e.status+" | "+e.stage+" | "+e.detail)].join("\n");
 }
 function add(stage,status,detail){
   const e={stage,status,detail:text(detail)};entries.push(e);const tr=document.createElement("tr");
   for(const val of [stage,status,e.detail]){const td=document.createElement("td");td.textContent=val;if(val===status)td.className="state "+status;tr.append(td);}
   $("results").append(tr);updateReport();
 }
 async function step(name,fn,detail){
   try{const value=await fn();add(name,"PASS",typeof detail==="function"?detail(value):detail||"OK");return {ok:true,value};}
   catch(e){add(name,"FAIL",fmt(e));return {ok:false};}
 }
 function decode(s){const raw=atob(s),b=new Uint8Array(raw.length);for(let i=0;i<raw.length;i++)b[i]=raw.charCodeAt(i);return b;}
 function exact(b){return b.buffer.slice(b.byteOffset,b.byteOffset+b.byteLength);}
 function preview(w){
   if(shown)return;shown=true;const ws=w.worksheets[0];$("preview").replaceChildren();
   if(!ws){$("preview").textContent="Workbook không có sheet.";return;}
   const caption=document.createElement("p");caption.textContent=ws.name+" — "+ws.rowCount+" dòng";$("preview").append(caption);
   const table=document.createElement("table");
   for(let r=1;r<=Math.min(5,ws.rowCount);r++){const tr=document.createElement("tr");for(let c=1;c<=Math.min(10,Math.max(ws.columnCount,1));c++){const td=document.createElement("td");td.textContent=ws.getRow(r).getCell(c).text;tr.append(td);}table.append(tr);}
   $("preview").append(table);
 }
 async function parserTests(label,b,expected,ext="xlsx"){
   if(!b){add(label+" parser","SKIP","Không nhận được byte.");return;}
   const hash=await step(label+" SHA-256 JS",()=>xlsxSha256(b),h=>h);
   if(expected&&hash.ok)add(label+" đối chiếu SHA",""+(hash.value===expected.sha256&&b.length===expected.length?"PASS":"FAIL"),b.length+" byte; SHA C# "+expected.sha256);
   if(ext!=="xlsx"){add(label+" XLSX parser","SKIP","Không áp dụng cho "+ext);return;}
   await step(label+" ZIP JS (EOCD)",()=>inspectXlsxBytes(b),r=>r.length+" byte; header "+r.header+"; EOCD offset "+r.eocd);
   for(const [kind,input,opts] of [["ArrayBuffer",()=>exact(b),undefined],["Uint8Array",()=>b,undefined],["Base64",()=>bytesToBase64(b),{base64:true}]]){
     await step(label+" ExcelJS: "+kind,async()=>{const w=new ExcelJS.Workbook();await w.xlsx.load(input(),opts);if(!w.worksheets.length)throw Error("Không có worksheet.");preview(w);return w;},w=>w.worksheets.map(s=>s.name+" ("+s.rowCount+" dòng, "+s.columnCount+" cột)").join("; "));
   }
   await step(label+" readChecklist (schema test)",()=>readChecklist(ExcelJS,b),r=>r.sheetName+"; "+r.rows.length+" hạng mục STT");
 }
 function reset(label){entries=[];context=["Thời điểm: "+new Date().toISOString(),"Chế độ: "+label,"ExcelJS 4.4.0 · "+navigator.userAgent];shown=false;$("results").replaceChildren();$("preview").textContent="Chưa có dữ liệu.";updateReport();}
 function setBusy(on){busy=on;for(const id of ["open","sample","com","export","pasteTest"])$(id).disabled=on;for(const id of ["copy","save"])$(id).disabled=on||entries.length===0;}
 async function runFile(){
   reset("File chọn từ máy");setBusy(true);$("status").textContent="Đang kiểm tra…";
   try{
     const pick=await request("open",{},600000);if(!pick){add("Hộp thoại Windows","SKIP","Đã hủy chọn file.");return;}
     context.push("Định dạng: "+pick.name.split(".").pop());add("Hộp thoại Windows","PASS","Đã chọn file");
     const ext=pick.name.split(".").pop().toLowerCase();
     await step("Thông tin môi trường",()=>request("info"),r=>JSON.stringify(r));
     const tok={token:pick.token};
     const prob=await step("C# đọc độc lập (FileStream)",()=>request("probe",tok),r=>r.length+" byte; header "+r.header+"; SHA-256 "+r.sha256);
     const p=prob.value;
     if(p){add("Nhận diện định dạng",p.header.startsWith("3c 23 23 20 4e 41 53 43")?"FAIL":"PASS",p.header.startsWith("3c 23 23 20 4e 41 53 43")?"Header <## NASC — nghi DRM; liên hệ IT, không tự giải mã.":p.header);add("C# ZipArchive",ext!=="xlsx"?"SKIP":p.zipStatus==="OK"?"PASS":"FAIL",ext!=="xlsx"?"Không áp dụng cho "+ext:p.zipStatus+" · "+p.entryCount+" entries · "+p.zipDetail);}
     let b=null, host=null;
     try{
       const begin=await step("CAD readBegin",()=>request("readBegin",tok),r=>r.length+" byte, chunk "+r.chunkSize);
       if(begin.ok){
         const {length,chunkSize}=begin.value;
         const read=await step("CAD readChunk (Base64 chia khối)",async()=>{
           if(!Number.isSafeInteger(length)||length<0||length>32*1024*1024||!Number.isSafeInteger(chunkSize)||chunkSize<1||chunkSize>512*1024)throw Error("Metadata kích thước không hợp lệ.");
           const bytes=new Uint8Array(length);
           for(let o=0;o<length;o+=chunkSize){const d=decode(await request("readChunk",tok));if(d.length!==Math.min(chunkSize,length-o))throw Error("Sai độ dài khối tại offset "+o);bytes.set(d,o);}return bytes;
         },r=>r.length+" byte nhận tại JS");
         b=read.value;
         if(read.ok){const end=await step("CAD readEnd (IncrementalHash C#)",()=>request("readEnd",tok),r=>r.length+" byte · "+r.zipStatus+" · SHA-256 "+r.sha256+" "+r.zipDetail);
           host=end.value;
           if(host&&p)add("So sánh SHA hai đường C#",host.sha256===p.sha256&&host.length===p.length?"PASS":"FAIL","FileStream độc lập vs IncrementalHash");
         }
       }
     }finally{try{await request("release",tok);}catch(e){add("Giải phóng phiên đọc","FAIL",fmt(e));}}
     await parserTests("Đường chia khối",b,host||p,ext);
     if(p&&p.directBase64!==null&&p.directBase64!==undefined){
       const direct=await step("Base64 trực tiếp (không chia khối)",()=>decode(p.directBase64),r=>r.length+" byte");
       await parserTests("Đường trực tiếp",direct.value,p,ext);
     }else add("Base64 trực tiếp","SKIP","Không có dữ liệu hoặc file > 1 MiB.");
   }catch(e){add("Điều phối kiểm thử","FAIL",fmt(e));}
   finally{setBusy(false);$("status").textContent="Đã hoàn tất. Xem FAIL (nếu có) và sao chép/lưu báo cáo.";}
 }
 async function runSample(){
   reset("Mẫu nhúng, không qua chọn file hoặc truyền file từ C#");setBusy(true);$("status").textContent="Đang đọc mẫu nhúng…";
   try{const b=decode($("sample-data").textContent.trim());context.push("File: synthetic.xlsx");
     const expected=JSON.parse($("sample-meta").textContent);
     await parserTests("Mẫu nhúng",b,expected);
   }catch(e){add("Mẫu nhúng","FAIL",fmt(e));}finally{setBusy(false);$("status").textContent="Đã hoàn tất kiểm thử mẫu nhúng.";}
 }
 async function runCom(){
   reset("Excel COM / read-only");setBusy(true);$("status").textContent="Đang kiểm tra COM…";
   try{
     const pick=await request("open",{},600000);if(!pick){add("D2","SKIP","Đã hủy");return;}
     const result=await request("comRead",{token:pick.token},600000);
     if(!result){add("D","SKIP","Chưa xác nhận quyền");return;}
     for(const item of result.log)add(item.stage,item.status,item.detail);
     if(!result.sheets.length){add("D5 JSON → WebView2","SKIP","Không có sheet");return;}
     const valid=result.sheets.every(s=>Array.isArray(s.values)&&s.values.length===Math.min(s.rows,5)&&s.values.every(r=>r.length===Math.min(s.cols,10)));
     add("D5 JSON → WebView2",valid?"PASS":"FAIL",result.sheets.length+" sheet preview; nội dung không ghi vào log.");
     $("preview").replaceChildren();
     for(const s of result.sheets){
       const h=document.createElement("p");h.textContent=s.name+" · "+s.rows+" × "+s.cols+" · bắt đầu R"+s.startRow+"C"+s.startCol;$("preview").append(h);
       const table=document.createElement("table");
       s.values.forEach((row,i)=>{const tr=document.createElement("tr");row.forEach((v,j)=>{const td=document.createElement("td");td.textContent=text(v)+(s.formulas[i][j]?" ["+s.formulas[i][j]+"]":"");tr.append(td);});table.append(tr);});
       $("preview").append(table);
     }
   }catch(e){add("COM","FAIL",fmt(e));}finally{setBusy(false);$("status").textContent="Đã hoàn tất kiểm thử COM.";}
 }
 $("com").onclick=()=>{if(!busy)runCom();};
 $("export").onclick=async()=>{if(busy)return;reset("Xuất mẫu giả lập qua COM");setBusy(true);try{const r=await request("comExport",{},600000);if(r)for(const e of r.log)add(e.stage,e.status,e.detail);else add("D6","SKIP","Đã hủy");}catch(e){add("D6","FAIL",fmt(e));}finally{setBusy(false);$("status").textContent="Hoàn tất D6.";}};
 $("pasteTest").onclick=()=>{if(busy)return;reset("Paste bảng được phép");const v=$("paste").value;if(!v){add("D8","SKIP","Chưa dán dữ liệu");return;}const rows=v.replace(/\r\n/g,"\n").trimEnd().split("\n").map(r=>r.split("\t"));add("D8 Paste TSV","PASS",rows.length+" dòng, tối đa "+Math.max(...rows.slice(0,10000).map(r=>r.length))+" cột; nội dung không ghi log.");$("paste").value="";setBusy(false);};
 $("open").onclick=()=>{if(!busy)runFile();};
 $("sample").onclick=()=>{if(!busy)runSample();};
 $("copy").onclick=async()=>{try{await request("copy",{text:$("report").value});$("status").textContent="Đã sao chép nhật ký.";}catch(e){$("status").textContent="Không sao chép: "+fmt(e)+" — có thể chọn và copy từ ô Nhật ký.";}};
 $("save").onclick=async()=>{try{if(await request("saveReport",{text:$("report").value},600000))$("status").textContent="Đã lưu báo cáo.";}catch(e){$("status").textContent="Không lưu: "+fmt(e);}};
 if(native)native.postMessage({kind:"ready"});else for(const id of ["open","com","export"])$(id).disabled=true;
})();
