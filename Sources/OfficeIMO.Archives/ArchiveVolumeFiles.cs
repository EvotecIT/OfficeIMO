using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Cuts a finished archive into volume files: a split ZIP's <c>.z01</c>… volumes ending with the <c>.zip</c> path,
/// or numbered <c>.001</c>… byte slices for every other format.</summary>
internal static class ArchiveVolumeFiles {
    internal static void CheckAbsent(string target, bool zip) {
        string first = zip ? Name(target, zip, 0, 2) : Name(target, zip, 0, 1);
        if (File.Exists(first) || Directory.Exists(first)) throw new IOException("Archive creation requires a new destination path: " + first);
    }

    /// <summary>Publishes the staged archive as volumes. ZIP volumes start where the writer placed them; byte slices start
    /// every <paramref name="volumeSize"/> bytes. Nothing is left behind when a volume cannot be published.</summary>
    internal static IReadOnlyList<string> Publish(string staged, string target, IReadOnlyList<long>? zipStarts, long volumeSize) {
        long length = new FileInfo(staged).Length;
        bool zip = zipStarts != null;
        var starts = new List<long>();
        if (zip) starts.AddRange(zipStarts!.Where(start => start == 0 || start < length));
        else for (long start = 0; start == 0 || start < length; start += volumeSize) starts.Add(start);
        if (starts.Count > ZipArchiveWriter.MaximumVolumes)
            throw new IOException("An archive is cut into at most " + ZipArchiveWriter.MaximumVolumes + " volumes; choose a larger volume size.");
        if (zip && starts.Count == 1) MarkSingleSegment(staged);
        var names = new string[starts.Count];
        for (int index = 0; index < names.Length; index++) {
            names[index] = Name(target, zip, index, names.Length);
            if (File.Exists(names[index]) || Directory.Exists(names[index]))
                throw new IOException("Archive creation requires a new destination path: " + names[index]);
        }
        string directory = Path.GetDirectoryName(target)!;
        var published = new List<string>();
        try {
            using var source = new FileStream(staged, FileMode.Open, FileAccess.Read, FileShare.Read);
            var buffer = new byte[81920];
            for (int index = 0; index < names.Length; index++) {
                long end = index + 1 < starts.Count ? starts[index + 1] : length;
                string part = Path.Combine(directory, ".officeimo-archive-" + Guid.NewGuid().ToString("N") + ".tmp");
                try {
                    using (var output = new FileStream(part, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                        source.Position = starts[index];
                        for (long remaining = end - starts[index]; remaining > 0;) {
                            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
                            if (read == 0) throw new IOException("The staged archive ended early.");
                            output.Write(buffer, 0, read);
                            remaining -= read;
                        }
                    }
                    OfficeFileCommit.PublishGuardedFileIfAbsent(part, names[index]);
                    published.Add(names[index]);
                } finally {
                    if (File.Exists(part)) File.Delete(part);
                }
            }
        } catch {
            foreach (string name in published) File.Delete(name);
            throw;
        }
        return Array.AsReadOnly(names);
    }

    private static string Name(string target, bool zip, int index, int count) =>
        !zip ? target + "." + (index + 1).ToString("D3", CultureInfo.InvariantCulture)
            : index == count - 1 ? target
            : Path.ChangeExtension(target, ".z" + (index + 1).ToString("D2", CultureInfo.InvariantCulture));

    /// <summary>A split ZIP that fits one volume keeps its offsets but swaps the split marker for the single-segment one.</summary>
    private static void MarkSingleSegment(string staged) {
        using var file = new FileStream(staged, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        uint marker = ZipArchiveWriter.SingleSegmentMarker;
        file.Write(new[] { (byte)marker, (byte)(marker >> 8), (byte)(marker >> 16), (byte)(marker >> 24) }, 0, 4);
    }
}
