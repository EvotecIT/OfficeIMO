using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Archives.LinuxPackages;

namespace OfficeIMO.Archives.Xar;

/// <summary>The heap range that holds a member's data and the checksums declared for it.</summary>
/// <param name="Offset">Start of the stored bytes in the archive.</param>
/// <param name="PackedSize">Stored size.</param>
/// <param name="Size">Decoded size.</param>
/// <param name="Compression">How the bytes are encoded.</param>
/// <param name="Archived">Checksum of the stored bytes, when it uses a known algorithm.</param>
/// <param name="Extracted">Checksum of the decoded bytes, when it uses a known algorithm.</param>
internal sealed record XarData(long Offset, long PackedSize, long Size, ArchiveCompression Compression,
    PackageHash? Archived, PackageHash? Extracted);

/// <summary>Reads the header and the XML table of contents of a XAR archive.</summary>
internal static class XarArchiveDirectory {
    internal const string FormatName = "XAR";
    internal const string UnsupportedEncoding = "XAR_ENCODING";
    private const int HeaderLength = 28;

    internal static bool HasSignature(byte[] data, int length) =>
        length >= 4 && data[0] == 'x' && data[1] == 'a' && data[2] == 'r' && data[3] == '!';

    /// <summary>Adds the members in document order and returns their data by ordinal.</summary>
    internal static IReadOnlyList<XarData?> Read(PackageArchiveIndex archive, CancellationToken token) {
        var header = new byte[HeaderLength];
        archive.Position = 0;
        archive.ChargeWork(HeaderLength);
        archive.Fill(header, HeaderLength, token);
        if (!HasSignature(header, HeaderLength)) throw archive.Corrupt(0, "the XAR signature");
        int headerSize = header[4] << 8 | header[5];
        if (headerSize < HeaderLength) throw archive.Corrupt(4, "a header of at least 28 bytes");
        long packed = Read64(archive, header, 8), size = Read64(archive, header, 16);
        archive.CheckSpan(headerSize, packed);
        archive.ChargeMetadata(size);
        archive.ChargeWork(packed);
        archive.ChargeWork(size);

        var toc = new Toc(archive, checked(headerSize + packed), token);
        using (Stream content = XarMemberReader.OpenZlib(archive, headerSize, packed, size, token)) toc.Parse(content);
        CheckToc(archive, toc, headerSize, packed, HeaderAlgorithm(archive, header, headerSize, token), token);
        return toc.AddMembers();
    }

    private static long Read64(PackageArchiveIndex archive, byte[] data, int offset) {
        ulong value = 0;
        for (int i = 0; i < 8; i++) value = value << 8 | data[offset + i];
        return value <= long.MaxValue ? (long)value : throw archive.Corrupt(offset, "an in-range table of contents size");
    }

    /// <summary>The checksum the header names, null for none, or an empty string for a number this reader does not know.</summary>
    private static string? HeaderAlgorithm(PackageArchiveIndex archive, byte[] header, int headerSize, CancellationToken token) {
        uint number = (uint)(header[24] << 24 | header[25] << 16 | header[26] << 8 | header[27]);
        // A longer header can name the algorithm. In the plain header 3 and 4 stand for SHA-256 and SHA-512.
        if (number == 3 && headerSize > HeaderLength) {
            var name = new byte[headerSize - HeaderLength];
            archive.ChargeWork(name.Length);
            archive.Position = HeaderLength;
            archive.Fill(name, name.Length, token);
            int end = Array.IndexOf(name, (byte)0);
            return Algorithm(Encoding.ASCII.GetString(name, 0, end < 0 ? name.Length : end)) ?? string.Empty;
        }
        return number switch { 0 => null, 1 => "SHA1", 2 => "MD5", 3 => "SHA256", 4 => "SHA512", _ => string.Empty };
    }

    private static string? Algorithm(string? style) => style?.Trim().ToUpperInvariant() switch {
        "SHA1" => "SHA1", "MD5" => "MD5", "SHA256" => "SHA256", "SHA512" => "SHA512", _ => null
    };

    /// <summary>Checks the stored, compressed table of contents against the checksum it says is in the heap.</summary>
    private static void CheckToc(PackageArchiveIndex archive, Toc toc, long start, long length, string? expected, CancellationToken token) {
        if (toc.ChecksumStyle == null || string.Equals(toc.ChecksumStyle.Trim(), "none", StringComparison.OrdinalIgnoreCase)) {
            if (expected != null) throw archive.Corrupt(24, "the table of contents checksum that the header declares");
            return;
        }
        string algorithm = Algorithm(toc.ChecksumStyle)
            ?? throw new NotSupportedException("The XAR table of contents checksum " + toc.ChecksumStyle + " is not supported.");
        if (expected != algorithm) throw archive.Corrupt(24, "the checksum algorithm of the table of contents");
        if (toc.ChecksumSize != PackageHash.Size(algorithm)) throw archive.Corrupt(start, "a table of contents checksum of its algorithm's size");
        var value = new byte[toc.ChecksumSize];
        archive.Position = toc.HeapStart(toc.ChecksumOffset, value.Length);
        archive.Fill(value, value.Length, token);
        var hash = new PackageHash(algorithm, value);
        using var running = hash.Start();
        if (running == null) return;
        archive.Position = start;
        var buffer = new byte[(int)Math.Min(length, 81920)];
        for (long remaining = length; remaining > 0;) {
            int count = (int)Math.Min(buffer.Length, remaining);
            archive.Fill(buffer, count, token);
            running.AppendData(buffer, 0, count);
            remaining -= count;
        }
        if (!hash.Matches(running)) throw hash.Mismatch("The XAR table of contents");
    }

    /// <summary>One file element. Elements come in any order, so its meaning is settled after the whole table was read.</summary>
    private sealed class Node {
        internal int Parent;
        internal string? Id, Name, Type, LinkId, Target, User, Group, Encoding;
        internal bool TargetIsDirectory, HasData;
        internal int? Mode;
        internal ulong? UserId, GroupId;
        internal DateTimeOffset? Modified, Accessed, Changed;
        internal long? Offset, PackedSize, Size;
        internal PackageHash? Archived, Extracted;
    }

    private sealed class Toc(PackageArchiveIndex archive, long heap, CancellationToken token) {
        private readonly List<Node> _nodes = new();

        internal string? ChecksumStyle { get; private set; }
        internal long ChecksumOffset { get; private set; }
        internal long ChecksumSize { get; private set; }

        internal void Parse(Stream content) {
            var settings = new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true,
                IgnoreWhitespace = true, CloseInput = false
            };
            try {
                using XmlReader reader = XmlReader.Create(content, settings);
                reader.MoveToContent();
                if (reader.LocalName != "xar") throw Corrupt("a xar root element");
                bool found = false;
                Children(reader, name => {
                    if (name != "toc" || found) { reader.Skip(); return; }
                    found = true;
                    ReadToc(reader);
                });
                if (!found) throw Corrupt("a toc element");
                while (reader.Read()) token.ThrowIfCancellationRequested();
            } catch (Exception error) when (error is XmlException or DecoderFallbackException) {
                throw ArchiveCorruption.Create("The XAR table of contents is not valid XML. " + error.Message, error);
            }
            // The XML can end before the compressed data does.
            var rest = new byte[512];
            while (content.Read(rest, 0, rest.Length) > 0) token.ThrowIfCancellationRequested();
        }

        /// <summary>Calls <paramref name="child"/> on every child element, which it has to consume, and moves past the element.</summary>
        private static void Children(XmlReader reader, Action<string> child) {
            bool empty = reader.IsEmptyElement;
            reader.Read();
            if (empty) return;
            while (reader.NodeType != XmlNodeType.EndElement) {
                if (reader.NodeType == XmlNodeType.Element) child(reader.LocalName);
                else reader.Read();
            }
            reader.Read();
        }

        // Folders nest without recursion, so the depth limit rather than the stack bounds them.
        private void ReadToc(XmlReader reader) {
            var open = new Stack<int>();
            bool empty = reader.IsEmptyElement;
            reader.Read();
            if (empty) return;
            while (true) {
                token.ThrowIfCancellationRequested();
                if (reader.NodeType == XmlNodeType.EndElement) {
                    if (open.Count == 0) break;
                    open.Pop();
                    reader.Read();
                } else if (reader.NodeType != XmlNodeType.Element) {
                    reader.Read();
                } else if (reader.LocalName == "file") {
                    ArchiveLimits.Check(open.Count + 1, archive.PathDepth, nameof(ArchiveReaderOptions.MaxPathDepth));
                    ArchiveLimits.Check(_nodes.Count + 1, archive.EntryLimit, nameof(ArchiveReaderOptions.MaxEntryCount));
                    archive.ChargeMetadata(256);
                    _nodes.Add(new Node { Parent = open.Count == 0 ? -1 : open.Peek(), Id = Keep(reader.GetAttribute("id")) });
                    if (!reader.IsEmptyElement) open.Push(_nodes.Count - 1);
                    reader.Read();
                } else if (open.Count != 0) {
                    ReadProperty(reader, _nodes[open.Peek()]);
                } else if (reader.LocalName == "checksum" && ChecksumStyle == null) {
                    ChecksumStyle = Keep(reader.GetAttribute("style")) ?? throw Corrupt("a checksum style");
                    Children(reader, name => {
                        if (name == "offset") ChecksumOffset = Number(reader);
                        else if (name == "size") ChecksumSize = Number(reader);
                        else reader.Skip();
                    });
                } else {
                    reader.Skip();
                }
            }
            reader.Read();
        }

        private void ReadProperty(XmlReader reader, Node node) {
            switch (reader.LocalName) {
                case "name": node.Name = PathText(reader); break;
                case "type":
                    node.LinkId = Keep(reader.GetAttribute("link"));
                    node.Type = Text(reader);
                    break;
                case "link":
                    node.TargetIsDirectory = reader.GetAttribute("type") == "directory";
                    node.Target = PathText(reader);
                    break;
                case "mode": node.Mode = Mode(Text(reader)); break;
                case "uid": node.UserId = Identifier(Text(reader)); break;
                case "gid": node.GroupId = Identifier(Text(reader)); break;
                case "user": node.User = Text(reader); break;
                case "group": node.Group = Text(reader); break;
                case "mtime": node.Modified = Time(Text(reader)); break;
                case "atime": node.Accessed = Time(Text(reader)); break;
                case "ctime": node.Changed = Time(Text(reader)); break;
                case "data":
                    node.HasData = true;
                    Children(reader, name => ReadData(reader, name, node));
                    break;
                // Extended attributes carry a name and data of their own.
                default: reader.Skip(); break;
            }
        }

        private void ReadData(XmlReader reader, string name, Node node) {
            switch (name) {
                case "offset": node.Offset = Number(reader); break;
                case "length": node.PackedSize = Number(reader); break;
                case "size": node.Size = Number(reader); break;
                case "archived-checksum": node.Archived = Checksum(reader); break;
                case "extracted-checksum": node.Extracted = Checksum(reader); break;
                case "encoding":
                    node.Encoding = Keep(reader.GetAttribute("style"));
                    reader.Skip();
                    break;
                default: reader.Skip(); break;
            }
        }

        private PackageHash? Checksum(XmlReader reader) {
            string? algorithm = Algorithm(reader.GetAttribute("style"));
            string text = Text(reader);
            if (algorithm == null) return null;
            return PackageHash.Parse(algorithm, text.Trim()) ?? throw Corrupt("a complete " + algorithm + " checksum");
        }

        private string Text(XmlReader reader) => Keep(reader.ReadElementContentAsString())!;

        private string? Keep(string? text) {
            if (text != null) archive.ChargeMetadata(2L * text.Length);
            return text;
        }

        /// <summary>A name or link target. One that XML cannot carry as it is comes in base64.</summary>
        private string PathText(XmlReader reader) {
            bool encoded = reader.GetAttribute("enctype") == "base64";
            string text = Text(reader);
            if (encoded) {
                byte[] bytes;
                try { bytes = Convert.FromBase64String(text); }
                catch (FormatException error) { throw ArchiveCorruption.Create(FormatName + " data is invalid: expected a base64 name.", error); }
                return archive.DecodeName(bytes, 0, bytes.Length, 0);
            }
            if (text.Length == 0) throw Corrupt("a nonempty name");
            ArchiveLimits.Check(text.Length, archive.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
            return text;
        }

        private long Number(XmlReader reader) =>
            long.TryParse(Text(reader).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out long value) ? value
                : throw Corrupt("an in-range number");

        private static ulong? Identifier(string text) =>
            ulong.TryParse(text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out ulong value) ? value : null;

        private static int? Mode(string text) {
            text = text.Trim();
            if (text.Length is 0 or > 10) return null;
            int mode = 0;
            foreach (char digit in text) {
                if (digit is < '0' or > '7') return null;
                mode = (mode << 3 | digit - '0') & 0xffff;
            }
            return mode & 4095;
        }

        private static DateTimeOffset? Time(string text) =>
            DateTimeOffset.TryParse(text.Trim(), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                out DateTimeOffset value) ? value : null;

        private OfficeInvalidFileException Corrupt(string expected) =>
            ArchiveCorruption.Create("The XAR table of contents is invalid: expected " + expected + ".");

        /// <summary>The archive offset of a heap range, which has to end inside the file.</summary>
        internal long HeapStart(long offset, long length) {
            if (offset > archive.Length - heap) throw archive.Corrupt(heap, "a heap that holds every declared range");
            archive.CheckSpan(heap + offset, length);
            return heap + offset;
        }

        internal IReadOnlyList<XarData?> AddMembers() {
            var data = new List<XarData?>(_nodes.Count);
            var paths = new string[_nodes.Count];
            var ids = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int i = 0; i < _nodes.Count; i++) {
                token.ThrowIfCancellationRequested();
                Node node = _nodes[i];
                string name = node.Name ?? throw Corrupt("a name for every file");
                if (name.IndexOf('/') >= 0) throw Corrupt("one path segment in a file name");
                if (node.Parent >= 0) {
                    if (_nodes[node.Parent].Type != "directory") throw Corrupt("files only inside a directory");
                    string parent = paths[node.Parent];
                    ArchiveLimits.Check((long)parent.Length + 1 + name.Length, archive.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
                    name = parent + "/" + name;
                    archive.ChargeMetadata(2L * name.Length);
                }
                paths[i] = name;
                if (node.Id != null && !ids.ContainsKey(node.Id)) ids.Add(node.Id, i);
            }
            for (int i = 0; i < _nodes.Count; i++) {
                token.ThrowIfCancellationRequested();
                Node node = _nodes[i];
                ArchiveEntryKind kind = Kind(node);
                XarData? content = kind == ArchiveEntryKind.File ? Data(node) : null;
                ArchiveInspectionDiagnostic? diagnostic = null;
                string? target = null;
                if (kind == ArchiveEntryKind.SymbolicLink) {
                    target = node.Target ?? throw Corrupt("a target for every symbolic link");
                } else if (kind == ArchiveEntryKind.HardLink) {
                    // The file with the data says "original" instead of the id of another file.
                    if (!ids.TryGetValue(node.LinkId!, out int source) || Kind(_nodes[source]) != ArchiveEntryKind.File)
                        throw Corrupt("a hard link to a file in the archive");
                    target = paths[source];
                }
                if (kind is not (ArchiveEntryKind.File or ArchiveEntryKind.Directory)) {
                    diagnostic = new ArchiveInspectionDiagnostic("ARCHIVE_MEMBER_KIND", "Only regular files and directory records have readable content.");
                } else if (content?.Compression == ArchiveCompression.Unknown) {
                    diagnostic = new ArchiveInspectionDiagnostic(UnsupportedEncoding, "The member encoding " + node.Encoding + " is not supported.");
                }
                var entry = new ArchiveEntry(i, paths[i], null, paths[i], content?.Size ?? 0, null, null, null,
                    content?.Compression ?? ArchiveCompression.Stored, null, null, null, null, null, null, diagnostic,
                    compressedLength: content?.PackedSize ?? 0, lastWriteTime: node.Modified, kind: kind, linkTarget: target, unixMode: node.Mode) {
                    LastAccessTime = node.Accessed, LastAttributeChangeTime = node.Changed, LinkTargetIsDirectory = node.TargetIsDirectory,
                    Owner = node.User == null && node.Group == null && node.UserId == null && node.GroupId == null ? null
                        : new ArchiveOwner(node.User, node.Group, node.UserId, node.GroupId)
                };
                archive.AddMember(entry, content == null ? null : new[] { (content.Offset, content.PackedSize) });
                data.Add(content);
            }
            return data;
        }

        private static ArchiveEntryKind Kind(Node node) => node.Type switch {
            "directory" => ArchiveEntryKind.Directory,
            "symlink" => ArchiveEntryKind.SymbolicLink,
            "hardlink" when node.LinkId is not (null or "original") => ArchiveEntryKind.HardLink,
            "file" or "hardlink" or null => ArchiveEntryKind.File,
            _ => ArchiveEntryKind.Special
        };

        /// <summary>The data of a file, or null for an empty one, which has none.</summary>
        private XarData? Data(Node node) {
            if (!node.HasData) return null;
            long packed = node.PackedSize ?? throw Corrupt("a stored length for every file");
            long size = node.Size ?? throw Corrupt("a size for every file");
            long offset = HeapStart(node.Offset ?? throw Corrupt("a heap offset for every file"), packed);
            ArchiveCompression compression = node.Encoding switch {
                null or "application/octet-stream" => ArchiveCompression.Stored,
                // The name says gzip, but the data is a zlib stream.
                "application/x-gzip" or "application/zlib" => ArchiveCompression.Deflate,
                "application/x-bzip2" => ArchiveCompression.BZip2,
                "application/x-lzma" => ArchiveCompression.Lzma,
                "application/x-xz" => ArchiveCompression.Xz,
                _ => ArchiveCompression.Unknown
            };
            if (compression == ArchiveCompression.Stored && packed != size) throw Corrupt("equal sizes for an unencoded file");
            return new XarData(offset, packed, size, compression, node.Archived, node.Extracted);
        }
    }
}
