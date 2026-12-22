using System;
using System.IO;
using System.Reflection;

namespace HybridPortable;

internal static class EmbeddedFiles
{
    private static readonly Lazy<Assembly> CoreAssembly =
        new(() => Assembly.Load(Read("vendor.Microsoft.Web.WebView2.Core.dll")));
    private static readonly Lazy<Assembly> WinFormsAssembly =
        new(() => Assembly.Load(Read("vendor.Microsoft.Web.WebView2.WinForms.dll")));

    public static Stream Open(string name) =>
        typeof(EmbeddedFiles).Assembly.GetManifestResourceStream(name)
        ?? throw new FileNotFoundException("Thiếu tài nguyên trong EXE.", name);

    public static byte[] Read(string name)
    {
        using var source = Open(name);
        using var copy = new MemoryStream();
        source.CopyTo(copy);
        return copy.ToArray();
    }

    public static Assembly? ResolveAssembly(object sender, ResolveEventArgs args)
    {
        // WinForms and the host must share the same Core assembly instance.
        return new AssemblyName(args.Name).Name switch
        {
            "Microsoft.Web.WebView2.Core" => CoreAssembly.Value,
            "Microsoft.Web.WebView2.WinForms" => WinFormsAssembly.Value,
            _ => null
        };
    }

    public static string PrepareLoader()
    {
        const string fileName = "WebView2Loader.dll";
        byte[] bytes = Read("vendor." + fileName);
        string expected = Sha256(bytes);
        string folder = Path.Combine(UserFolder, "Loader", expected);
        Directory.CreateDirectory(folder);

        string dll = Path.Combine(folder, fileName);
        if (!File.Exists(dll))
        {
            string staging = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var file = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    file.Write(bytes, 0, bytes.Length);
                try { File.Move(staging, dll); }
                catch (IOException) when (File.Exists(dll)) { } // Another instance finished first.
            }
            finally
            {
                File.Delete(staging);
            }
        }

        if (!string.Equals(Sha256(File.ReadAllBytes(dll)), expected, StringComparison.Ordinal))
            throw new InvalidDataException($"Bản WebView2Loader.dll trong bộ nhớ đệm không khớp với EXE. Thư mục: {folder}");
        return folder;
    }

    private static string Sha256(byte[] data)
    {
        using var sha = System.Security.Cryptography.SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "").ToLowerInvariant();
    }

    public static string UserFolder { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Excel_Input_Diagnostic");
}
