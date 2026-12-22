using System;
using System.IO;

namespace HybridPortable;

// Ghi nhị phân (Excel, JSON) vào file tạm cùng thư mục, rồi đổi tên khi xong.
internal sealed class NativeSave : IDisposable
{
    private const long MaxLength = 256L * 1024 * 1024;
    private readonly string finalPath;
    private readonly string staging;
    private FileStream? stream;
    private long written;

    public NativeSave(string path)
    {
        finalPath = path;
        string folder = Path.GetDirectoryName(path) ?? throw new IOException("Thư mục đích không hợp lệ.");
        staging = Path.Combine(folder, ".checksheet-" + Guid.NewGuid().ToString("N") + ".tmp");
        stream = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None);
    }

    public void Write(string base64)
    {
        if (base64.Length > 1_048_576) throw new IOException("Khối dữ liệu quá lớn.");
        byte[] bytes = Convert.FromBase64String(base64);
        if (written + bytes.Length > MaxLength) throw new IOException("File vượt giới hạn lưu.");
        (stream ?? throw new InvalidOperationException()).Write(bytes, 0, bytes.Length);
        written += bytes.Length;
    }

    public void Complete()
    {
        if (written == 0) throw new IOException("Dữ liệu rỗng.");
        stream?.Dispose();
        stream = null;
        // Người dùng đã đồng ý ghi đè trong hộp thoại Lưu. Thay file cũ bằng file mới trong một bước.
        if (File.Exists(finalPath)) File.Replace(staging, finalPath, null);
        else File.Move(staging, finalPath);
    }

    public void Dispose()
    {
        try { stream?.Dispose(); }
        catch (IOException) { }
        stream = null;
        try { File.Delete(staging); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
