using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

namespace Ecc.Desktop;

internal static class EccUpdateVerifier
{
    internal const long MaxArchive = 512L << 20;
    internal const long MaxExpanded = 1L << 30;

    internal static long ValidateManifest(byte[] manifest, byte[] signature, string version, string channel)
    {
        ArgumentNullException.ThrowIfNull(version);
        ArgumentNullException.ThrowIfNull(channel);
        if (manifest.Length is 0 or > 65536) throw new InvalidDataException("Invalid update manifest size.");
        using var stream = typeof(EccUpdateVerifier).Assembly.GetManifestResourceStream("Ecc.UpdatePublicKey.pem")
            ?? throw new InvalidOperationException("This build has no trusted update key.");
        using var next = typeof(EccUpdateVerifier).Assembly.GetManifestResourceStream("Ecc.UpdateNextPublicKey.pem");
        if (!Verify(stream, manifest, signature) && (next == null || !Verify(next, manifest, signature)))
            throw new InvalidDataException("Invalid update signature.");
        return ReadManifest(manifest, version, channel).Length;
    }

    private static bool Verify(Stream stream, byte[] manifest, byte[] signature)
    {
        using var reader = new StreamReader(stream);
        var pem = reader.ReadToEnd();
        var fields = PemEncoding.Find(pem);
        if (pem[fields.Label] != "PUBLIC KEY") throw new InvalidDataException("Expected a public update key.");
        using var rsa = RSA.Create();
        rsa.ImportFromPem(pem);
        return rsa.KeySize >= 2048 && signature.Length == rsa.KeySize / 8 &&
            rsa.VerifyData(manifest, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
    }

    private static (long Length, string Hash) ReadManifest(byte[] bytes, string? expectedVersion, string? expectedChannel)
    {
        using var json = JsonDocument.Parse(bytes, new JsonDocumentOptions { AllowDuplicateProperties = false, MaxDepth = 2 });
        var root = json.RootElement;
        var version = root.GetProperty("version").GetString();
        var channel = root.GetProperty("channel").GetString();
        var length = root.GetProperty("length").GetInt64();
        var hash = root.GetProperty("sha256").GetString();
        if (root.EnumerateObject().Count() != 9 || root.GetProperty("schema").GetInt32() != 1 ||
            !root.TryGetProperty("dataSchema", out var dataSchema) || dataSchema.GetInt32() != 1 ||
            root.GetProperty("minUpdater").GetInt32() != 1 || root.GetProperty("architecture").GetString() != "win-x64" ||
            version is not { Length: <= 200 } || !Regex.IsMatch(version,
                @"\A(0|[1-9][0-9]*)(\.(0|[1-9][0-9]*)){2}(-[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*)?(\+[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*)?\z",
                RegexOptions.NonBacktracking) ||
            channel is not ("Stable" or "Beta") || (channel == "Stable" && version.Split('+')[0].Contains('-')) ||
            (expectedVersion != null && version != expectedVersion) || (expectedChannel != null && channel != expectedChannel) ||
            root.GetProperty("file").GetString() != $"ECC-{version}-win-x64.zip" ||
            length is <= 0 or > MaxArchive || hash is not { Length: 64 } || !hash.All(char.IsAsciiHexDigit))
            throw new InvalidDataException("Unexpected update manifest fields.");
        return (length, hash);
    }

    // Also compiled as a standalone verifier without the host's other I/O helpers.
    [DllImport("kernel32.dll")]
    private static extern bool GetFileInformationByHandleEx(SafeFileHandle handle, int kind, byte[] data, int size);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)]
    private static extern uint GetFinalPathNameByHandle(SafeFileHandle handle, StringBuilder text, uint capacity, uint flags);

    internal static FileStream OpenPackageFile(string path)
    {
        var full=Path.GetFullPath(path);
        if(full.Length<3 || !char.IsAsciiLetter(full[0]) || full[1]!=':' || full.AsSpan(2).Contains(':') ||
            new DriveInfo(full[..3]).DriveType==DriveType.Network)
            throw new InvalidDataException("Choose a local package file.");
        var current=full[..3];
        foreach(var part in full[3..].Split('\\')){
            current=Path.Combine(current,part);
            if(File.GetAttributes(current).HasFlag(FileAttributes.ReparsePoint))
                throw new InvalidDataException("Update files cannot use links.");
        }
        var file=File.OpenRead(full);
        try{
            var info=new byte[24]; // FILE_STANDARD_INFO.NumberOfLinks
            var expected=@"\\?\"+full;
            var actual=new StringBuilder(expected.Length+1);
            var count=GetFinalPathNameByHandle(file.SafeFileHandle,actual,(uint)actual.Capacity,0);
            if(count==0 || count>=actual.Capacity || !expected.Equals(actual.ToString(),StringComparison.OrdinalIgnoreCase) ||
                !GetFileInformationByHandleEx(file.SafeFileHandle,1,info,info.Length) || BitConverter.ToUInt32(info,16)!=1)
                throw new InvalidDataException("Update files must be regular files with one local name.");
            return file;
        }catch{file.Dispose();throw;}
    }

    // Caller must supply the same bytes authenticated by ValidateManifest.
    internal static long ValidatePackage(string zipPath, byte[] manifest)
    {
        var (length, hash) = ReadManifest(manifest, null, null);
        using var file = OpenPackageFile(zipPath);
        if (file.Length != length || !Convert.ToHexString(SHA256.HashData(file)).Equals(hash, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Update package length or SHA-256 mismatch.");
        file.Position = 0;
        using var archive = new ZipArchive(file, ZipArchiveMode.Read);
        if (archive.Entries.Count > 4096) throw new InvalidDataException("Too many update files.");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long remaining = MaxExpanded;
        var buffer = new byte[81920];
        using var inventory = typeof(EccUpdateVerifier).Assembly.GetManifestResourceStream("Ecc.UpdateFiles.txt")
            ?? throw new InvalidOperationException("This build lacks the update inventory.");
        using var reader = new StreamReader(inventory);
        var required = new HashSet<string>(StringComparer.Ordinal);
        while (reader.ReadLine() is string path)
            if (!Owned(path) || !required.Add(path)) throw new InvalidDataException("Invalid update inventory.");
        if (required.Count == 0 || required.Count != archive.Entries.Count)
            throw new InvalidDataException("Update file count differs from the required inventory.");
        foreach (var entry in archive.Entries)
        {
            var name = entry.FullName;
            if (!required.Remove(name) || !names.Add(name) || entry.Length <= 0 || entry.Length > remaining ||
                (entry.ExternalAttributes & 0x410) != 0 || ((entry.ExternalAttributes >> 28) & 15) is not (0 or 8))
                throw new InvalidDataException("Unexpected, duplicate, empty or unsafe update entry.");
            remaining -= entry.Length;
            using var input = entry.Open();
            long actual = 0;
            int count;
            while ((count = input.Read(buffer)) != 0)
                if ((actual += count) > entry.Length) throw new InvalidDataException("Oversized update entry.");
            if (actual != entry.Length) throw new InvalidDataException("Truncated update entry.");
        }
        return MaxExpanded-remaining;
    }

    private static bool Owned(string name)
    {

        if (name.Length > 240) return false;
        var parts = name.Split('/');
        foreach (var part in parts)
            if (!Regex.IsMatch(part, @"\A[A-Za-z0-9_][-A-Za-z0-9_.]*\z") || part.EndsWith('.') ||
                Regex.IsMatch(part, @"\A(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])(\.|\z)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                return false;
        var extension = Path.GetExtension(name).ToLowerInvariant();
        return parts switch
        {
            ["Desktop", _] => extension == ".ps1" && !parts[1].StartsWith("Test-", StringComparison.OrdinalIgnoreCase),
            ["Desktop", "Web", _] => extension is ".html" or ".js" or ".css" or ".svg",
            ["Desktop", "Host", "bin", "Portable", _] => parts[^1] is "Ecc.Desktop.dll" or "Ecc.ProfileTypes.dll" or "Microsoft.Web.WebView2.Core.dll" or
                "Microsoft.Web.WebView2.WinForms.dll" or "WebView2Loader.dll" ||
                parts[^1] is "Ecc.Desktop.deps.json" or "Ecc.Desktop.runtimeconfig.json",
            ["Modules", _] => extension is ".cs" or ".ps1" or ".psm1",
            _ => false
        };
    }
}


