using System.Formats.Tar;
using System.IO.Compression;
using System.Text.RegularExpressions;
using MimeKit;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>One message of a collection, with a name that is stable between runs.</summary>
internal sealed record MailItem(string Collection, string Name, byte[] Data);

internal static class MailSources {
    private static readonly string[] MessageExtensions = [".eml", ".msg", ".txt"];

    // Text and expected results that the MimeKit samples keep next to their messages.
    private static readonly Regex OtherContent = new("^(rtf|text|html|encoders|encodings)/|-summary\\.txt$|^messages/body\\.", RegexOptions.CultureInvariant);

    /// <summary>
    /// Reads every message below a directory. Files in the mbox format are cut at the separators that MimeKit finds, so
    /// that all parsers get the same bytes. The MimeKit lane of the email checks compares how many messages each finds.
    /// </summary>
    internal static IEnumerable<MailItem> ReadDirectory(string collection, string root) {
        foreach (string path in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)
                     .Where(path => !path.Contains(Path.DirectorySeparatorChar + ".git" + Path.DirectorySeparatorChar, StringComparison.Ordinal))
                     .Where(path => MessageExtensions.Contains(Path.GetExtension(path).ToLowerInvariant()))
                     .Order(StringComparer.Ordinal)) {
            string name = Path.GetRelativePath(root, path).Replace('\\', '/');
            if (OtherContent.IsMatch(name)) continue;
            byte[] data = File.ReadAllBytes(path);
            switch (EmailDocument.DetectFormat(data)) {
                case EmailFileFormat.Eml:
                    yield return new MailItem(collection, name, data);
                    break;
                case EmailFileFormat.Mbox:
                    foreach (MailItem item in ReadMbox(collection, name, data)) yield return item;
                    break;
            }
        }
    }

    internal static IEnumerable<MailItem> ReadMbox(string collection, string name, byte[] data) {
        var starts = new List<int>();
        using (var stream = new MemoryStream(data, writable: false)) {
            var parser = new MimeKit.MimeParser(stream, MimeFormat.Mbox);
            while (!parser.IsEndOfStream) {
                using MimeMessage message = parser.ParseMessage();
                starts.Add((int)parser.MboxMarkerOffset);
            }
        }
        for (int index = 0; index < starts.Count; index++) {
            int start = Array.IndexOf(data, (byte)'\n', starts[index]) + 1;
            int end = index + 1 < starts.Count ? starts[index + 1] : data.Length;
            yield return new MailItem(collection, $"{name}#{index + 1}", data[start..end]);
        }
    }

    /// <summary>Reads files straight from a .tar.gz archive; nothing is written to disk. Takes every <paramref name="step"/>th file.</summary>
    internal static IEnumerable<MailItem> ReadTarGz(string collection, string path, int step) {
        using FileStream file = File.OpenRead(path);
        using var gzip = new GZipStream(file, CompressionMode.Decompress);
        using var tar = new TarReader(gzip);
        long index = 0;
        while (tar.GetNextEntry() is { } entry) {
            if (entry.EntryType is not (TarEntryType.RegularFile or TarEntryType.V7RegularFile)) continue;
            if (index++ % step != 0) continue;
            using var content = new MemoryStream();
            entry.DataStream?.CopyTo(content);
            yield return new MailItem(collection, entry.Name, content.ToArray());
        }
    }
}
