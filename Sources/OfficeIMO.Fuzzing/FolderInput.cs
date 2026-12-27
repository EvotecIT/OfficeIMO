using System.IO.Compression;

namespace OfficeIMO.Fuzzing;

/// <summary>
/// Inputs that a reader takes as several files, such as a browser profile or a mail folder. They are kept as one ZIP, so the
/// mutator can change a single file and leave the others alone.
/// </summary>
internal static class FolderInput {
    private const int MaxFiles = 64;

    public static byte[] Pack(IEnumerable<(string Name, byte[] Data)> files) {
        var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string name, byte[] data) in files) {
                using Stream entry = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
                entry.Write(data, 0, data.Length);
            }
        }
        return output.ToArray();
    }

    public static byte[] PackFolder(string folder) =>
        Pack(Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
            .Select(path => (Path.GetRelativePath(folder, path).Replace('\\', '/'), File.ReadAllBytes(path))));

    /// <summary>The files of the input. Names that are not plain relative paths belong to the harness, not to the reader, and are left out.</summary>
    public static IReadOnlyList<(string Name, byte[] Data)> Unpack(byte[] input) {
        var files = new List<(string, byte[])>();
        using var zip = new ZipArchive(new MemoryStream(input), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in zip.Entries.Take(MaxFiles)) {
            if (!IsPlain(entry.FullName) || entry.Length > input.Length * 4L) continue;
            using Stream stream = entry.Open();
            var data = new MemoryStream();
            stream.CopyTo(data);
            files.Add((entry.FullName, data.ToArray()));
        }
        return files;
    }

    /// <summary>Writes the files to a folder that is deleted when <paramref name="read"/> returns.</summary>
    public static void Open(byte[] input, Action<string> read) => InTemporaryFolder(folder => {
        foreach ((string name, byte[] data) in Unpack(input)) {
            string path = Path.Combine(folder, name.Replace('/', Path.DirectorySeparatorChar));
            // A name that is a file here can be a folder in another entry.
            if (File.Exists(path) || Directory.Exists(path)) continue;
            string parent = Path.GetDirectoryName(path)!;
            if (Ancestors(folder, parent).Any(File.Exists)) continue;
            Directory.CreateDirectory(parent);
            File.WriteAllBytes(path, data);
        }
        read(folder);
    });

    public static void InTemporaryFolder(Action<string> action) {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-fuzz-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            action(folder);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static IEnumerable<string> Ancestors(string root, string path) {
        for (string? current = path; current is not null && current.Length > root.Length; current = Path.GetDirectoryName(current)) yield return current;
    }

    private static bool IsPlain(string name) => name.Length is > 0 and < 120 && name.Split('/').All(static part =>
        part.Length > 0 && part[0] is not (' ' or '.') && part[^1] is not (' ' or '.')
        && part.All(static character => char.IsAsciiLetterOrDigit(character) || character is ' ' or '.' or '-' or '_')
        && !IsDevice(part.Split('.')[0].TrimEnd()));

    private static bool IsDevice(string name) => name.ToUpperInvariant() is "CON" or "PRN" or "AUX" or "NUL"
        || name.Length == 4 && (name.StartsWith("COM", StringComparison.OrdinalIgnoreCase) || name.StartsWith("LPT", StringComparison.OrdinalIgnoreCase));
}
