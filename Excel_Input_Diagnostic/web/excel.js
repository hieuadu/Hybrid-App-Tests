"use strict";
// Đọc checklist và ghi file Excel kết quả bằng ExcelJS (MIT).

const RESULT_SHEET = "Kết quả";

// Chuẩn hóa ngay tại ranh giới parser: chỉ gửi đúng byteOffset/byteLength,
// không dựa vào cách JSZip nhận biết ArrayBuffer ở các runtime khác nhau.
function xlsxBytes(buffer){
  if(ArrayBuffer.isView(buffer)) return new Uint8Array(buffer.buffer,buffer.byteOffset,buffer.byteLength);
  if(buffer instanceof ArrayBuffer) return new Uint8Array(buffer);
  throw Error("Checklist không phải dữ liệu nhị phân.");
}
function inspectXlsxBytes(buffer){
  const b=xlsxBytes(buffer);
  const header=Array.from(b.subarray(0,8),v=>v.toString(16).padStart(2,"0")).join(" ");
  let eocd=-1;
  // EOCD: 22 bytes tối thiểu + comment tối đa 65535 bytes.
  for(let i=b.length-22;i>=Math.max(0,b.length-65557);i--){
    if(b[i]===0x50&&b[i+1]===0x4b&&b[i+2]===5&&b[i+3]===6&&
      i+22+(b[i+20]|(b[i+21]<<8))<=b.length){eocd=i;break;}
  }
  const info={length:b.length,header,eocd};
  if(b.length>=8&&b[0]===0xd0&&b[1]===0xcf&&b[2]===0x11&&b[3]===0xe0)
    throw Error("Định dạng OLE/XLS hoặc XLSX mã hóa bằng mật khẩu; chỉ xử lý bằng phương thức được IT cho phép. "+b.length+" byte, header "+header);
  if(eocd<0)
    throw Error("Checklist thiếu bản ghi cuối thư mục ZIP (EOCD). "+b.length+" byte, header "+header+". Hãy kiểm tra lại file XLSX.");
  return info;
}
function bytesToBase64(b){
  let binary="";
  for(let i=0;i<b.length;i+=0x8000) binary+=String.fromCharCode.apply(null,b.subarray(i,i+0x8000));
  return btoa(binary);
}
async function loadXlsxWorkbook(ExcelJS,buffer){
  const bytes=xlsxBytes(buffer);
  inspectXlsxBytes(bytes);
  try{
    const workbook=new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes);
    return workbook;
  }catch(first){
    // ExcelJS 4.4.0 hỗ trợ rõ ràng load(base64, {base64:true}).
    // Không bỏ qua lỗi nội dung; chỉ thử lại biểu diễn nhị phân khi parser báo lỗi ZIP/kiểu dữ liệu.
    if(!/zip|central directory|binary|buffer|data type/i.test(String(first?.message||first))) throw first;
    try{
      const workbook=new ExcelJS.Workbook();
      await workbook.xlsx.load(bytesToBase64(bytes),{base64:true});
      return workbook;
    }catch(second){
      throw Error("ExcelJS không đọc được XLSX bằng cả Uint8Array và Base64: "+String(second?.message||second)+" (lần đầu: "+String(first?.message||first)+")");
    }
  }
}

// SHA-256 độc lập: WebCrypto là đường chính, bản tính thuần JS dự phòng khi
// runtime không cung cấp crypto.subtle. Chỉ chạy với checklist, không tăng RAM CAD.
async function xlsxSha256(buffer){
  const b=xlsxBytes(buffer);
  const hex=bytes=>Array.from(bytes,v=>v.toString(16).padStart(2,"0")).join("");
  if(globalThis.crypto?.subtle){
    try{return hex(new Uint8Array(await globalThis.crypto.subtle.digest("SHA-256",b)));}
    catch(_){/* dùng fallback */}
  }
  const K=[
    0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
    0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
    0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
    0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
    0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
    0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
    0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
    0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  const h=new Uint32Array([0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19]);
  const w=new Uint32Array(64);
  const total=Math.ceil((b.length+9)/64)*64, bitLength=b.length*8;
  const rotr=(x,n)=>(x>>>n)|(x<<(32-n));
  const at=i=>{
    if(i<b.length)return b[i];
    if(i===b.length)return 128;
    if(i>=total-8){
      const power=total-1-i;
      return Math.floor(bitLength/Math.pow(256,power))&255;
    }
    return 0;
  };
  for(let offset=0;offset<total;offset+=64){
    for(let j=0;j<16;j++){
      const p=offset+j*4;
      w[j]=(at(p)<<24)|(at(p+1)<<16)|(at(p+2)<<8)|at(p+3);
    }
    for(let j=16;j<64;j++){
      const x=w[j-15],y=w[j-2];
      w[j]=(w[j-16]+(rotr(x,7)^rotr(x,18)^(x>>>3))+w[j-7]+(rotr(y,17)^rotr(y,19)^(y>>>10)))>>>0;
    }
    let [a,c1,c2,d,e,f,g,g1]=h;
    for(let j=0;j<64;j++){
      const t1=(g1+(rotr(e,6)^rotr(e,11)^rotr(e,25))+((e&f)^(~e&g))+K[j]+w[j])>>>0;
      const t2=((rotr(a,2)^rotr(a,13)^rotr(a,22))+((a&c1)^(a&c2)^(c1&c2)))>>>0;
      g1=g;g=f;f=e;e=(d+t1)>>>0;d=c2;c2=c1;c1=a;a=(t1+t2)>>>0;
    }
    [a,c1,c2,d,e,f,g,g1].forEach((v,i)=>{h[i]=(h[i]+v)>>>0;});
  }
  return Array.from(h,v=>v.toString(16).padStart(8,"0")).join("");
}


function cellText(cell){
  const v=cell?.value;
  if(v==null) return "";
  if(typeof v==="object"){
    if(v.richText) return v.richText.map(r=>r.text).join("");
    if("result" in v && v.result!=null && typeof v.result!=="object") return String(v.result);
    if(v.text) return String(v.text);
    if(v.formula||v.sharedFormula) return "";
  }
  return String(v);
}
function cellNumber(cell){
  const v=cell?.value;
  if(typeof v==="number") return v;
  if(v&&typeof v==="object"&&typeof v.result==="number") return v.result;
  const n=Number(String(cellText(cell)).replace(",",".").trim());
  return cellText(cell).trim()!==""&&Number.isFinite(n)?n:null;
}
function cellFormula(cell){
  const v=cell?.value;
  if(v&&typeof v==="object"&&v.formula) return v.formula;
  if(v&&typeof v==="object"&&v.sharedFormula) return cell.formula||null;
  return null;
}

function checklistSheet(workbook){
  return workbook.getWorksheet("Checklist")||workbook.worksheets.find(ws=>ws.state!=="hidden"&&ws.name!==RESULT_SHEET);
}

async function readChecklist(ExcelJS,buffer){
  const workbook=await loadXlsxWorkbook(ExcelJS,buffer);
  const sheet=checklistSheet(workbook);
  if(!sheet) throw Error("File Excel không có sheet Checklist.");
  const header=sheet.getRow(1);
  const find=(pattern,fallback)=>{
    for(let c=1;c<=Math.max(header.cellCount,7);c++) if(pattern.test(cellText(header.getCell(c)).trim())) return c;
    return fallback;
  };
  const col={stt:find(/^stt$/i,1),name:find(/hạng mục/i,2),design:find(/thiết kế/i,3),unit:find(/đơn vị/i,4),
    rule:find(/rule/i,5),result:find(/kết quả/i,6),note:find(/ghi chú/i,7)};
  const rows=[];
  for(let r=2;r<=sheet.rowCount;r++){
    const row=sheet.getRow(r);
    const stt=cellNumber(row.getCell(col.stt));
    if(stt==null) continue;
    rows.push({row:r,stt,name:cellText(row.getCell(col.name)),design:cellNumber(row.getCell(col.design)),
      designText:cellText(row.getCell(col.design)),unit:cellText(row.getCell(col.unit)),
      ruleText:cellText(row.getCell(col.rule)),formula:cellFormula(row.getCell(col.result)),
      sourceNote:cellText(row.getCell(col.note))});
  }
  if(!rows.length) throw Error("Sheet "+sheet.name+" không có hạng mục (cột STT trống).");
  return {sheetName:sheet.name,columns:col,rows};
}

