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
        var source = ReaderSource.FromPath(path, effectiveReaderOptions.ComputeHashes, cancellationToken);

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
        return Read(stream, ReaderSource.FromName(sourceName, "document.xml", effectiveReaderOptions), effectiveReaderOptions, options, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> Read(Stream stream, ReaderSource source, ReaderOptions effectiveReaderOptions, ReaderXmlOptions? xmlOptions, CancellationToken cancellationToken) {
        var options = Normalize(xmlOptions);
        var sourcePath = source.Path;
        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            effectiveReaderOptions.MaxInputBytes,
            out var ownsParseStream,
            cancellationToken);

        try {
            source.Measure(parseStream, effectiveReaderOptions.ComputeHashes, cancellationToken);
            long start = parseStream.Position;
            List<StructuredRow>? rows = null;
            string? parseError = null;
            try {
                rows = ReadRows(parseStream, options, cancellationToken);
            } catch (OfficeLimitExceededException ex) {
                parseError = "The XML was read as plain text. " + ex.Message;
            } catch (Exception ex) when (ex is not OperationCanceledException) {
                parseError = "XML parse error: " + ex.GetType().Name + ".";
            }
            if (parseError != null) {
                yield return source.Enrich(BuildWarningChunk(sourcePath, "xml-warning-0000", parseError), effectiveReaderOptions.ComputeHashes);
                parseStream.Position = start;
                ReaderOptions textOptions = effectiveReaderOptions;
                if (textOptions.TextEncoding == null && DetectEncoding(parseStream) is { } encoding) {
                    textOptions = effectiveReaderOptions.Copy();
                    textOptions.TextEncoding = encoding;
                }
                parseStream.Position = start;
                foreach (ReaderChunk chunk in TextReaderAdapter.ReadUnparsed(parseStream, sourcePath, ReaderInputKind.Xml, "xml", textOptions, cancellationToken)) {
                    yield return source.Enrich(chunk, effectiveReaderOptions.ComputeHashes);
                }
                yield break;
            }
            if (rows!.Count == 0) {
                yield return source.Enrich(BuildWarningChunk(sourcePath, "xml-warning-0001", "XML document does not contain a root element."), effectiveReaderOptions.ComputeHashes);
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
        ReaderSource source,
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

            yield return source.Enrich(new ReaderChunk {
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
            }, computeHashes);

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

        /// <summary>Whether any name has been counted.</summary>
        internal readonly bool HasAny => _name1 != null;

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
}
