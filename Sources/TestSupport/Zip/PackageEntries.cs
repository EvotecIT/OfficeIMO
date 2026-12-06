using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.TestSupport;

/// <summary>
/// Reads and rewrites entries of saved ZIP packages (Open XML, Visio and similar) in tests, without the Open XML SDK.
/// Entry names may start with "/" as part names do. Reading or replacing a missing entry fails with an exception
/// that names the entry. Rewrites of a byte array return a new package and leave the source untouched.
/// </summary>
internal static class PackageEntries {
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    internal static ZipArchiveEntry Get(ZipArchive archive, string name, bool ignoreCase = false) {
        ZipArchiveEntry? entry = Find(archive, name, ignoreCase);
        return entry ?? throw new InvalidOperationException($"The package has no '{Normalize(name)}' entry.");
    }

    internal static bool Exists(ZipArchive archive, string name, bool ignoreCase = false) => Find(archive, name, ignoreCase) != null;

    internal static bool Exists(byte[] package, string name, bool ignoreCase = false) => Read(package, archive => Exists(archive, name, ignoreCase));

    internal static bool Exists(string path, string name, bool ignoreCase = false) => Read(path, archive => Exists(archive, name, ignoreCase));

    internal static List<string> Names(ZipArchive archive) => archive.Entries.Select(entry => entry.FullName).ToList();

    internal static List<string> Names(byte[] package) => Read(package, Names);

    internal static List<string> Names(string path) => Read(path, Names);

    internal static byte[] ReadBytes(ZipArchive archive, string name, bool ignoreCase = false) => ReadBytes(Get(archive, name, ignoreCase));

    internal static byte[] ReadBytes(byte[] package, string name, bool ignoreCase = false) => Read(package, archive => ReadBytes(archive, name, ignoreCase));

    internal static byte[] ReadBytes(string path, string name, bool ignoreCase = false) => Read(path, archive => ReadBytes(archive, name, ignoreCase));

    internal static string ReadText(ZipArchive archive, string name, bool ignoreCase = false) {
        using var reader = new StreamReader(Get(archive, name, ignoreCase).Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    internal static string ReadText(byte[] package, string name, bool ignoreCase = false) => Read(package, archive => ReadText(archive, name, ignoreCase));

    internal static string ReadText(string path, string name, bool ignoreCase = false) => Read(path, archive => ReadText(archive, name, ignoreCase));

    internal static XDocument ReadXml(ZipArchive archive, string name, LoadOptions options = LoadOptions.None, bool ignoreCase = false) {
        using Stream stream = Get(archive, name, ignoreCase).Open();
        return XDocument.Load(stream, options);
    }

    internal static XDocument ReadXml(byte[] package, string name, LoadOptions options = LoadOptions.None, bool ignoreCase = false) =>
        Read(package, archive => ReadXml(archive, name, options, ignoreCase));

    internal static XDocument ReadXml(string path, string name, LoadOptions options = LoadOptions.None, bool ignoreCase = false) =>
        Read(path, archive => ReadXml(archive, name, options, ignoreCase));

    /// <summary>Reads an XML entry from a package stream at its current position; the stream stays open.</summary>
    internal static XDocument ReadXml(Stream package, string name, LoadOptions options = LoadOptions.None, bool ignoreCase = false) {
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return ReadXml(archive, name, options, ignoreCase);
    }

    /// <summary>Reads every entry accepted by <paramref name="include"/> (all when null), keyed by entry name.</summary>
    internal static Dictionary<string, byte[]> ReadAll(byte[] package, Func<string, bool>? include = null) =>
        Read(package, archive => archive.Entries
            .Where(entry => include == null || include(entry.FullName))
            .ToDictionary(entry => entry.FullName, ReadBytes, StringComparer.Ordinal));

    /// <summary>Opens a copy of <paramref name="package"/> for update, applies <paramref name="change"/> and returns the result.</summary>
    internal static byte[] Modify(byte[] package, Action<ZipArchive> change) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        stream.Position = 0;
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) change(archive);
        return stream.ToArray();
    }

    /// <summary>Opens the package file for update and applies <paramref name="change"/> in place.</summary>
    internal static void Modify(string path, Action<ZipArchive> change) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update);
        change(archive);
    }

    /// <summary>Adds a new entry, even when one with the same name already exists.</summary>
    internal static void Add(ZipArchive archive, string name, byte[] content) {
        using Stream stream = archive.CreateEntry(Normalize(name)).Open();
        stream.Write(content, 0, content.Length);
    }

    internal static void Add(ZipArchive archive, string name, string text, Encoding? encoding = null) =>
        Add(archive, name, Encode(text, encoding));

    internal static byte[] Add(byte[] package, string name, byte[] content) => Modify(package, archive => Add(archive, name, content));

    internal static byte[] Add(byte[] package, string name, string text, Encoding? encoding = null) =>
        Modify(package, archive => Add(archive, name, text, encoding));

    /// <summary>Replaces the content of an existing entry; the entry moves to the end of the package.</summary>
    internal static void Replace(ZipArchive archive, string name, byte[] content, bool ignoreCase = false) {
        Get(archive, name, ignoreCase).Delete();
        Add(archive, name, content);
    }

    internal static void Replace(ZipArchive archive, string name, string text, Encoding? encoding = null) =>
        Replace(archive, name, Encode(text, encoding));

    internal static byte[] Replace(byte[] package, string name, byte[] content, bool ignoreCase = false) =>
        Modify(package, archive => Replace(archive, name, content, ignoreCase));

    internal static byte[] Replace(byte[] package, string name, string text, Encoding? encoding = null) =>
        Modify(package, archive => Replace(archive, name, text, encoding));

    internal static void Replace(string path, string name, byte[] content) => Modify(path, archive => Replace(archive, name, content));

    internal static void Replace(string path, string name, string text, Encoding? encoding = null) =>
        Modify(path, archive => Replace(archive, name, text, encoding));

    /// <summary>Writes an entry, replacing it when it exists and adding it otherwise.</summary>
    internal static void Write(ZipArchive archive, string name, string text, Encoding? encoding = null) {
        Find(archive, name, ignoreCase: false)?.Delete();
        Add(archive, name, text, encoding);
    }

    /// <summary>Replaces an existing text entry with <paramref name="change"/> applied to its content, written as UTF-8 without a BOM.</summary>
    internal static void Rewrite(ZipArchive archive, string name, Func<string, string> change) =>
        Replace(archive, name, change(ReadText(archive, name)));

    internal static byte[] Rewrite(byte[] package, string name, Func<string, string> change) =>
        Modify(package, archive => Rewrite(archive, name, change));

    internal static void Rewrite(string path, string name, Func<string, string> change) =>
        Modify(path, archive => Rewrite(archive, name, change));

    /// <summary>
    /// Passes each entry's name and text to <paramref name="change"/> and replaces the entries it returns new text for;
    /// entries it returns null for stay as they are.
    /// </summary>
    internal static byte[] RewriteAll(byte[] package, Func<string, string, string?> change) =>
        Modify(package, archive => {
            foreach (string name in Names(archive)) {
                if (change(name, ReadText(archive, name)) is { } replacement) Replace(archive, name, replacement);
            }
        });

    /// <summary>Replaces an existing XML entry after <paramref name="change"/> edits its root element.</summary>
    internal static void RewriteXml(ZipArchive archive, string name, Action<XElement> change, LoadOptions options = LoadOptions.None) {
        XDocument document = ReadXml(archive, name, options);
        change(document.Root ?? throw new InvalidOperationException($"The '{Normalize(name)}' entry has no root element."));
        Replace(archive, name, Serialize(document));
    }

    internal static byte[] RewriteXml(byte[] package, string name, Action<XElement> change, LoadOptions options = LoadOptions.None) =>
        Modify(package, archive => RewriteXml(archive, name, change, options));

    internal static void RewriteXml(string path, string name, Action<XElement> change, LoadOptions options = LoadOptions.None) =>
        Modify(path, archive => RewriteXml(archive, name, change, options));

    internal static void Remove(ZipArchive archive, string name) => Get(archive, name).Delete();

    internal static byte[] Remove(byte[] package, string name) => Modify(package, archive => Remove(archive, name));

    private static ZipArchiveEntry? Find(ZipArchive archive, string name, bool ignoreCase) {
        string normalized = Normalize(name);
        if (!ignoreCase) return archive.GetEntry(normalized);
        List<ZipArchiveEntry> matches = archive.Entries
            .Where(entry => string.Equals(entry.FullName, normalized, StringComparison.OrdinalIgnoreCase))
            .ToList();
        if (matches.Count > 1) {
            throw new InvalidOperationException($"The package has {matches.Count} entries named '{normalized}' when case is ignored.");
        }
        return matches.Count == 1 ? matches[0] : null;
    }

    private static string Normalize(string name) {
        if (name == null) throw new ArgumentNullException(nameof(name));
        return name.TrimStart('/');
    }

    private static byte[] ReadBytes(ZipArchiveEntry entry) {
        using Stream input = entry.Open();
        using var output = new MemoryStream();
        input.CopyTo(output);
        return output.ToArray();
    }

    private static byte[] Encode(string text, Encoding? encoding) {
        Encoding target = encoding ?? Utf8NoBom;
        byte[] preamble = target.GetPreamble();
        byte[] body = target.GetBytes(text);
        if (preamble.Length == 0) return body;
        var bytes = new byte[preamble.Length + body.Length];
        Buffer.BlockCopy(preamble, 0, bytes, 0, preamble.Length);
        Buffer.BlockCopy(body, 0, bytes, preamble.Length, body.Length);
        return bytes;
    }

    private static byte[] Serialize(XDocument document) {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings { Encoding = Utf8NoBom, Indent = false, NewLineHandling = NewLineHandling.None };
        using (XmlWriter writer = XmlWriter.Create(output, settings)) document.Save(writer);
        return output.ToArray();
    }

    private static T Read<T>(byte[] package, Func<ZipArchive, T> read) {
        using var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read);
        return read(archive);
    }

    private static T Read<T>(string path, Func<ZipArchive, T> read) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        return read(archive);
    }
}
