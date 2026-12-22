using System;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
namespace HybridPortable;
internal static class NativeProbe {
    public const int Limit=32*1024*1024;
    public const int DirectLimit=1024*1024;
    public static byte[] ReadBounded(string path) {
        using var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        if(stream.Length>Limit)throw new IOException("File > 32 MiB – vượt giới hạn của app kiểm thử.");
        byte[] bytes=new byte[(int)stream.Length]; int off=0;
        while(off<bytes.Length){int n=stream.Read(bytes,off,bytes.Length-off);if(n==0)throw new EndOfStreamException("File thiếu dữ liệu.");off+=n;}
        if(stream.ReadByte()!=-1)throw new IOException("Dung lượng file thay đổi khi đọc.");
        return bytes;
    }
    public static string Sha(byte[] bytes) {
        using var sha=SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","").ToLowerInvariant();
    }
    public static ProbeResult Inspect(byte[] bytes) {
        var r=new ProbeResult {length=bytes.Length, sha256=Sha(bytes),
          header=BitConverter.ToString(bytes,0,Math.Min(8,bytes.Length)).Replace("-"," ").ToLowerInvariant(),
          directBase64=bytes.Length<=DirectLimit?Convert.ToBase64String(bytes):null};
        try {
            using var mem=new MemoryStream(bytes,false);
            using var zip=new ZipArchive(mem,ZipArchiveMode.Read,false);
            r.entryCount=zip.Entries.Count;
            r.zipStatus=zip.GetEntry("[Content_Types].xml")!=null&&zip.GetEntry("xl/workbook.xml")!=null?"OK":"NOT_XLSX";
            if(r.zipStatus!="OK")r.zipDetail="ZIP không có thành phần XLSX bắt buộc.";
        } catch(Exception e) {r.zipStatus="ZIP_ERROR";r.zipDetail=e.GetType().Name+": "+e.Message;}
        return r;
    }
}
internal sealed class ProbeResult {
    public int length {get;set;}
    public string sha256 {get;set;}="";
    public string header {get;set;}="";
    public int entryCount {get;set;}
    public string zipStatus {get;set;}="";
    public string zipDetail {get;set;}="";
    public string? directBase64 {get;set;}
}
