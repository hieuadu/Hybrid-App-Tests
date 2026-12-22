using System;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Threading.Tasks;

namespace HybridPortable;

internal sealed class NativeFileRead : IDisposable
{
    public const long MaxLength = 512L * 1024 * 1024;
    public const int ChunkSize = 384 * 1024;

    private readonly FileStream stream;
    private readonly byte[] buffer = new byte[ChunkSize];
    private long offset;
    private bool reading;
    private IncrementalHash? hash;
    private string? finishedSha256;
    public string ZipStatus { get; private set; } = "NOT_CHECKED";
    public string ZipDetail { get; private set; } = "";

    public long Length { get; }

    public NativeFileRead(string path, bool inspectXlsx = false)
    {
        stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, ChunkSize,
            FileOptions.Asynchronous | FileOptions.SequentialScan);
        try
        {
            Length = stream.Length;
            if (Length > MaxLength) throw new IOException("File vượt giới hạn 512 MiB.");
            if (inspectXlsx)
            {
                hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
                try
                {
                    using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
                    if (archive.GetEntry("[Content_Types].xml") == null || archive.GetEntry("xl/workbook.xml") == null)
                    {
                        ZipStatus = "NOT_XLSX";
                        ZipDetail = "ZIP không có các thành phần bắt buộc của XLSX.";
                    }
                    else ZipStatus = "OK";
                }
                catch (Exception e) when (e is InvalidDataException || e is IOException || e is NotSupportedException)
                {
                    ZipStatus = "ZIP_ERROR";
                    ZipDetail = "C# không đọc được thư mục ZIP/XLSX: " + e.Message;
                }
                finally { stream.Position = 0; }
            }
        }
        catch
        {
            hash?.Dispose();
            stream.Dispose();
            throw;
        }
    }

    public async Task<string> ReadChunkAsync()
    {
        if (reading) throw new InvalidOperationException("Đang đọc một phần của cùng file.");
        reading = true;
        try
        {
            int count = (int)Math.Min(ChunkSize, Length - offset);
            int filled = 0;
            while (filled < count)
            {
                int n = await stream.ReadAsync(buffer, filled, count - filled);
                if (n == 0) throw new EndOfStreamException("File kết thúc trước khi đọc đủ dữ liệu.");
                filled += n;
            }
            hash?.AppendData(buffer, 0, count);
            offset += count;
            return Convert.ToBase64String(buffer, 0, count);
        }
        finally
        {
            reading = false;
        }
    }

    // SHA-256 trên chính bytes đã gửi đi, không đọc lại hoặc sửa file.
    public string FinishSha256()
    {
        if (hash == null) throw new InvalidOperationException("Phiên này không kiểm tra SHA-256.");
        if (reading || offset != Length) throw new InvalidOperationException("Chưa đọc đủ file để đối chiếu SHA-256.");
        return finishedSha256 ??= BitConverter.ToString(hash.GetHashAndReset()).Replace("-", "").ToLowerInvariant();
    }

    public void Dispose()
    {
        hash?.Dispose();
        stream.Dispose();
    }
}
