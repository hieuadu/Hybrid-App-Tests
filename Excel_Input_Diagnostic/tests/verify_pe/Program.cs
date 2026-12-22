using System.Reflection.PortableExecutable;
using System.Reflection.Metadata;
using System.Security.Cryptography;
using System.Buffers.Binary;
var f=args[0]; var dir=args[1];
using var reader=new PEReader(File.OpenRead(f));
var pe=reader.PEHeaders;
if(pe.CoffHeader.Machine!=Machine.Amd64 || pe.PEHeader!.Subsystem!=Subsystem.WindowsGui) throw new Exception("Invalid target");
Console.WriteLine($"{pe.CoffHeader.Machine}; {pe.PEHeader.Subsystem}; CLR={pe.CorHeader!.Flags}");
var md=reader.GetMetadataReader(); var assembly=md.GetAssemblyDefinition(); Console.WriteLine($"Version: {assembly.Version}");
var res=reader.GetSectionData(pe.CorHeader.ResourcesDirectory.RelativeVirtualAddress).GetContent();
var got=new HashSet<string>();
foreach(var h in md.ManifestResources){
 var r=md.GetManifestResource(h); var name=md.GetString(r.Name);
 if(!r.Implementation.IsNil) throw new Exception("External resource "+name);
 int off=checked((int)r.Offset); int size=BinaryPrimitives.ReadInt32LittleEndian(res.AsSpan(off,4));
 var bytes=res.AsSpan(off+4,size);
 string source=name=="web.index.html"?Path.Combine(dir,"web","index.html"):Path.Combine(dir,"vendor",name["vendor.".Length..]);
 var same=bytes.SequenceEqual(File.ReadAllBytes(source));
 Console.WriteLine($"{name} | {size} | SHA256={Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant()} | {(same?"MATCH":"FAIL")}");
 if(!same) throw new Exception("Resource mismatch"); got.Add(name);
}
foreach(var x in Directory.EnumerateFiles(Path.Combine(dir,"vendor"))) if(!got.Contains("vendor."+Path.GetFileName(x))) throw new Exception("Missing "+x);
if(!got.Contains("web.index.html"))throw new Exception("Missing HTML");
Console.WriteLine("PASS PE x64 GUI; all expected resources embedded and byte-exact");
