namespace OfficeIMO.Reader.Xml;

/// <summary>
/// XML ingestion helpers for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static partial class XmlReaderAdapter {
    /// <summary>
    /// Reads XML content from a path with tree-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string path, ReaderOptions? readerOptions = null, ReaderXmlOptions? xmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(path, effectiveReaderOptions.MaxInputBytes);
        var source = BuildSourceMetadataFromPath(path, effectiveReaderOptions.ComputeHashes);

        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        foreach (var chunk in Read(fs, source, effectiveReaderOptions, xmlOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    /// <summary>
    /// Reads XML content from a stream with tree-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream stream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderXmlOptions? xmlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var options = Normalize(xmlOptions);
        var sourcePath = BuildLogicalSourcePath(sourceName, "document.xml");
        return Read(stream, new SourceMetadata { Path = sourcePath, SourceId = BuildSourceId(sourcePath) }, effectiveReaderOptions, options, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> Read(Stream stream, SourceMetadata source, ReaderOptions effectiveReaderOptions, ReaderXmlOptions? xmlOptions, CancellationToken cancellationToken) {
        var options = Normalize(xmlOptions);
        var sourcePath = source.Path;
        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            effectiveReaderOptions.MaxInputBytes,
            out var ownsParseStream,
            cancellationToken);
        UpdateSourceMetadataFromSeekableStream(source, parseStream, effectiveReaderOptions.ComputeHashes);

        long start = parseStream.Position;
        try {
            List<StructuredRow>? rows = null;
            string? parseError = null;
            try {
                rows = ReadRows(parseStream, options, cancellationToken);
            } catch (Exception ex) when (ex is not OperationCanceledException && !ReaderLimit.IsTerminal(ex)) {
                parseError = "XML parse error: " + ex.GetType().Name + ".";
            }
            if (parseError != null) {
                yield return EnrichChunk(BuildWarningChunk(sourcePath, "xml-warning-0000", parseError), source, effectiveReaderOptions.ComputeHashes);
                parseStream.Position = start;
                ReaderOptions textOptions = effectiveReaderOptions;
                if (textOptions.TextEncoding == null && DetectEncoding(parseStream) is { } encoding) {
                    textOptions = effectiveReaderOptions.Copy();
                    textOptions.TextEncoding = encoding;
                }
                parseStream.Position = start;
                foreach (ReaderChunk chunk in TextReaderAdapter.ReadUnparsed(parseStream, sourcePath, ReaderInputKind.Xml, "xml", textOptions, cancellationToken)) {
                    yield return EnrichChunk(chunk, source, effectiveReaderOptions.ComputeHashes);
                }
                yield break;
            }
            if (rows!.Count == 0) {
                yield return EnrichChunk(BuildWarningChunk(sourcePath, "xml-warning-0001", "XML document does not contain a root element."), source, effectiveReaderOptions.ComputeHashes);
                yield break;
            }

            foreach (var chunk in BuildStructuredChunks(source, rows!, options, effectiveReaderOptions.ComputeHashes, cancellationToken)) {
                yield return chunk;
            }
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }
    }

    /// <summary>Finds the encoding of XML without a byte order mark, from its first bytes or its declaration. Null means UTF-8.</summary>
    private static Encoding? DetectEncoding(Stream stream) {
        var prefix = new byte[256];
        int count = 0;
        for (int read; count < prefix.Length && (read = stream.Read(prefix, count, prefix.Length - count)) > 0;) count += read;
        if (count < 4) return null;
        switch (prefix[0], prefix[1], prefix[2], prefix[3]) {
            case (0, 0, 0, (byte)'<'): return new UTF32Encoding(bigEndian: true, byteOrderMark: false);
            case ((byte)'<', 0, 0, 0): return new UTF32Encoding(bigEndian: false, byteOrderMark: false);
            case (0, (byte)'<', 0, _): return Encoding.BigEndianUnicode;
            case ((byte)'<', 0, _, 0): return Encoding.Unicode;
        }
        string text = Encoding.ASCII.GetString(prefix, 0, count);
        int end = text.StartsWith("<?xml", StringComparison.Ordinal) ? text.IndexOf("?>", StringComparison.Ordinal) : -1;
        int name = end < 0 ? -1 : text.IndexOf("encoding", 0, end, StringComparison.Ordinal);
        int open = name < 0 ? -1 : text.IndexOfAny(new[] { '"', '\'' }, name, end - name);
        int close = open < 0 ? -1 : text.IndexOf(text[open], open + 1, end - open - 1);
        if (close < 0) return null;
        try {
            Encoding declared = Encoding.GetEncoding(text.Substring(open + 1, close - open - 1));
            // The declaration was readable as ASCII, so a two- or four-byte encoding is a wrong label.
            return declared.GetByteCount("<") == 1 ? declared : null;
        } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
            return null;
        }
    }

    private static IEnumerable<ReaderChunk> BuildStructuredChunks(
        SourceMetadata source,
        IReadOnlyList<StructuredRow> rows,
        ReaderXmlOptions options,
        bool computeHashes,
        CancellationToken cancellationToken) {
        if (rows.Count == 0) {
            yield break;
        }

        var path = source.Path;
        int index = 0;
        int chunkIndex = 0;
        while (index < rows.Count) {
            cancellationToken.ThrowIfCancellationRequested();

            int take = Math.Min(options.ChunkRows, rows.Count - index);
            var slice = new List<StructuredRow>(take);
            for (int i = 0; i < take; i++) {
                slice.Add(rows[index + i]);
            }

            var tableRows = slice
                .Select(static r => (IReadOnlyList<string>)new[] { r.Path, r.Type, r.Value })
                .ToArray();
            var columns = new[] { "Path", "Type", "Value" };

            var table = new ReaderTable {
                Title = Path.GetFileName(path),
                Columns = columns,
                ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, tableRows),
                Rows = tableRows,
                TotalRowCount = slice.Count,
                Truncated = false
            };

            yield return EnrichChunk(new ReaderChunk {
                Id = "xml-" + chunkIndex.ToString("D4", CultureInfo.InvariantCulture),
                Kind = ReaderInputKind.Xml,
                Location = new ReaderLocation {
                    Path = path,
                    BlockIndex = chunkIndex,
                    SourceBlockIndex = index
                },
                Text = BuildPlain(slice),
                Markdown = options.IncludeMarkdown ? BuildMarkdown(slice) : null,
                Tables = new[] { table }
            }, source, computeHashes);

            index += take;
            chunkIndex++;
        }
    }

    private struct SiblingNameCounter {
        private XName? _name1;
        private XName? _name2;
        private XName? _name3;
        private XName? _name4;
        private int _count1;
        private int _count2;
        private int _count3;
        private int _count4;
        private Dictionary<XName, int>? _overflow;

        public int Next(XName name) {
            if (_name1 == name) return ++_count1;
            if (_name2 == name) return ++_count2;
            if (_name3 == name) return ++_count3;
            if (_name4 == name) return ++_count4;

            if (_name1 == null) {
                _name1 = name;
                return _count1 = 1;
            }
            if (_name2 == null) {
                _name2 = name;
                return _count2 = 1;
            }
            if (_name3 == null) {
                _name3 = name;
                return _count3 = 1;
            }
            if (_name4 == null) {
                _name4 = name;
                return _count4 = 1;
            }

            if (_overflow == null) {
                _overflow = new Dictionary<XName, int>();
            }

            if (_overflow.TryGetValue(name, out var count)) {
                count++;
                _overflow[name] = count;
                return count;
            }

            _overflow.Add(name, 1);
            return 1;
        }
    }

    private static ReaderChunk BuildWarningChunk(string path, string id, string warning) {
        return new ReaderChunk {
            Id = id,
            Kind = ReaderInputKind.Xml,
            Location = new ReaderLocation { Path = path },
            Text = warning,
            Warnings = new[] { warning }
        };
    }

    private static string NormalizeText(string value) {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;

        var sb = new StringBuilder(value.Length);
        bool previousWhitespace = false;
        foreach (var ch in value) {
            if (char.IsWhiteSpace(ch)) {
                if (!previousWhitespace) {
                    sb.Append(' ');
                    previousWhitespace = true;
                }
            } else {
                sb.Append(ch);
                previousWhitespace = false;
            }
        }

        var normalized = sb.ToString().Trim();

        return normalized;
    }

    private static string BuildPlain(IReadOnlyList<StructuredRow> rows) {
        var sb = new StringBuilder();
        sb.AppendLine("Path | Type | Value");
        foreach (var row in rows) {
            sb.Append(row.Path);
            sb.Append(" | ");
            sb.Append(row.Type);
            sb.Append(" | ");
            sb.AppendLine(row.Value);
        }

        return sb.ToString().TrimEnd();
    }

    private static string BuildMarkdown(IReadOnlyList<StructuredRow> rows) {
        var sb = new StringBuilder();
        sb.AppendLine("| Path | Type | Value |");
        sb.AppendLine("| --- | --- | --- |");
        foreach (var row in rows) {
            sb.Append("| ");
            sb.Append(EscapeMarkdownCell(row.Path));
            sb.Append(" | ");
            sb.Append(EscapeMarkdownCell(row.Type));
            sb.Append(" | ");
            sb.Append(EscapeMarkdownCell(row.Value));
            sb.AppendLine(" |");
        }

        return sb.ToString().TrimEnd();
    }

    private static string EscapeMarkdownCell(string value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        return value.Replace("\\", "\\\\").Replace("|", "\\|");
    }

    private static ReaderXmlOptions Normalize(ReaderXmlOptions? options) {
        var source = options ?? new ReaderXmlOptions();

        var normalized = new ReaderXmlOptions {
            ChunkRows = source.ChunkRows,
            MaxDepth = source.MaxDepth,
            MaxNodes = source.MaxNodes,
            MaxScalarLength = source.MaxScalarLength,
            IncludeMarkdown = source.IncludeMarkdown
        };

        if (normalized.ChunkRows < 1) normalized.ChunkRows = 1;
        if (normalized.MaxDepth < 1 || normalized.MaxNodes < 1 || normalized.MaxScalarLength < 1)
            throw new ArgumentOutOfRangeException(nameof(options), "XML parser limits must be positive.");

        return normalized;
    }

    private static string BuildLogicalSourcePath(string? sourceName, string defaultName) {
        if (sourceName != null) {
            var trimmedSourceName = sourceName.Trim();
            if (trimmedSourceName.Length > 0) {
                return trimmedSourceName;
            }
        }

        return defaultName;
    }

    private static ReaderChunk EnrichChunk(ReaderChunk chunk, SourceMetadata source, bool computeHashes) {
        ArgumentNullException.ThrowIfNull(chunk);
        ArgumentNullException.ThrowIfNull(source);

        chunk.SourceId ??= source.SourceId;
        chunk.SourceHash ??= source.SourceHash;
        chunk.SourceLastWriteUtc ??= source.LastWriteUtc;
        chunk.SourceLength ??= source.Length;
        if (!chunk.TokenEstimate.HasValue) {
            chunk.TokenEstimate = EstimateTokenCount(chunk.Markdown ?? chunk.Text);
        }
        if (computeHashes && string.IsNullOrWhiteSpace(chunk.ChunkHash)) {
            chunk.ChunkHash = ComputeChunkHash(chunk);
        }

        return chunk;
    }

    private static int EstimateTokenCount(string? text) {
        var safeText = text ?? string.Empty;
        if (safeText.Length == 0) return 0;
        return Math.Max(1, (safeText.Length + 3) / 4);
    }

    private static string ComputeChunkHash(ReaderChunk chunk) => DocumentReaderEngine.ComputeChunkHash(chunk);

    private static SourceMetadata BuildSourceMetadataFromPath(string path, bool computeHash) {
        var normalizedPath = NormalizePathForId(path);
        var sourceId = BuildSourceId(normalizedPath);

        DateTime? lastWriteUtc = null;
        long? lengthBytes = null;
        try {
            var fileInfo = new FileInfo(path);
            if (fileInfo.Exists) {
                lastWriteUtc = fileInfo.LastWriteTimeUtc;
                lengthBytes = fileInfo.Length;
            }
        } catch {
            // Best-effort metadata.
        }

        return new SourceMetadata {
            Path = path,
            SourceId = sourceId,
            SourceHash = computeHash ? TryComputeFileSha256(path) : null,
            LastWriteUtc = lastWriteUtc,
            Length = lengthBytes
        };
    }

    private static void UpdateSourceMetadataFromSeekableStream(SourceMetadata source, Stream stream, bool computeHash) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(stream);

        try {
            if (stream.CanSeek) {
                source.Length = stream.Length;
            }
        } catch {
            // Best-effort metadata.
        }

        if (computeHash) {
            source.SourceHash ??= TryComputeStreamSha256(stream);
        }
    }

    private static string? TryComputeFileSha256(string path) {
        try {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            return ComputeSha256Hex(fs);
        } catch {
            return null;
        }
    }

    private static string? TryComputeStreamSha256(Stream stream) {
        if (stream == null || !stream.CanSeek) return null;

        long position;
        try {
            position = stream.Position;
        } catch {
            return null;
        }

        try {
            stream.Position = 0;
            var hash = ComputeSha256Hex(stream);
            stream.Position = position;
            return hash;
        } catch {
            try {
                stream.Position = position;
            } catch {
                // ignore
            }

            return null;
        }
    }

    private static string ComputeSha256Hex(string value) {
        using var sha = System.Security.Cryptography.SHA256.Create();
        var bytes = Encoding.UTF8.GetBytes(value ?? string.Empty);
        var hash = sha.ComputeHash(bytes);
        return ConvertToHexLower(hash);
    }

    private static string ComputeSha256Hex(Stream stream) {
        using var sha = System.Security.Cryptography.SHA256.Create();
        var hash = sha.ComputeHash(stream);
        return ConvertToHexLower(hash);
    }

    private static string ConvertToHexLower(byte[] bytes) {
        var sb = new StringBuilder(bytes.Length * 2);
        for (int i = 0; i < bytes.Length; i++) {
            sb.Append(bytes[i].ToString("x2", CultureInfo.InvariantCulture));
        }

        return sb.ToString();
    }

    private static string BuildSourceId(string sourceKey) {
        var normalized = sourceKey ?? string.Empty;
        if (Path.DirectorySeparatorChar == '\\') {
            normalized = normalized.ToLowerInvariant();
        }

        return "src:" + ComputeSha256Hex(normalized);
    }

    private static string NormalizePathForId(string path) {
        if (string.IsNullOrWhiteSpace(path)) return string.Empty;

        string fullPath;
        try {
            fullPath = Path.GetFullPath(path);
        } catch {
            fullPath = path;
        }

        return fullPath.Replace('\\', '/');
    }

    private sealed class StructuredRow {
        public StructuredRow(string path, string type, string value) {
            Path = path;
            Type = type;
            Value = value;
        }

        public string Path { get; }
        public string Type { get; }
        public string Value { get; }
    }

    private sealed class SourceMetadata {
        public string Path { get; set; } = string.Empty;
        public string SourceId { get; set; } = string.Empty;
        public string? SourceHash { get; set; }
        public DateTime? LastWriteUtc { get; set; }
        public long? Length { get; set; }
    }
}
