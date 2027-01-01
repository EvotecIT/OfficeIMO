namespace OfficeIMO.Reader.Toml;

/// <summary>
/// TOML ingestion helpers for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static class TomlReaderAdapter {
    private static readonly string[] Columns = { "Path", "Type", "Value" };

    /// <summary>
    /// Reads TOML content from a path into path/type/value chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string path, ReaderOptions? readerOptions = null, ReaderTomlOptions? tomlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(path, BuildLoadOptions(tomlOptions, effectiveReaderOptions.MaxInputBytes).MaxInputBytes);

        var source = ReaderSource.FromPath(path, effectiveReaderOptions.ComputeHashes, cancellationToken);

        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        foreach (var chunk in Read(fs, source, effectiveReaderOptions, tomlOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    /// <summary>
    /// Reads TOML content from a stream into path/type/value chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream stream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderTomlOptions? tomlOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        return Read(stream, ReaderSource.FromName(sourceName, "document.toml", effectiveReaderOptions), effectiveReaderOptions, tomlOptions, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> Read(Stream stream, ReaderSource source, ReaderOptions effectiveReaderOptions, ReaderTomlOptions? tomlOptions, CancellationToken cancellationToken) {
        int chunkRows = Math.Max(1, tomlOptions?.ChunkRows ?? new ReaderTomlOptions().ChunkRows);
        bool includeMarkdown = tomlOptions?.IncludeMarkdown ?? true;
        bool computeHashes = effectiveReaderOptions.ComputeHashes;
        TomlLoadOptions loadOptions = BuildLoadOptions(tomlOptions, effectiveReaderOptions.MaxInputBytes);

        TomlDocument? document = null;
        string? parseError = null;
        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            loadOptions.MaxInputBytes,
            out var ownsParseStream,
            cancellationToken);
        try {
            source.Measure(parseStream, computeHashes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            long start = parseStream.Position;
            try {
                document = TomlDocument.Load(parseStream, loadOptions);
            } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.Toml) {
                parseError = "The TOML was read as plain text. " + ReaderLimit.Exceeded(ex.LimitName, ex.Limit, ex).Message;
            } catch (TomlException ex) {
                parseError = "TOML parse error (" + ex.Code + "): " + ex.Message;
            }
            if (parseError != null) {
                yield return source.Enrich(BuildWarningChunk(source.Path, "toml-warning-0000", parseError), computeHashes);
                parseStream.Position = start;
                foreach (ReaderChunk chunk in TextReaderAdapter.ReadUnparsed(parseStream, source.Path, ReaderInputKind.Toml, "toml", effectiveReaderOptions, cancellationToken)) {
                    yield return source.Enrich(chunk, computeHashes);
                }
                yield break;
            }
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }

        var rows = new List<StructuredRow>(Math.Min(chunkRows, 1024));
        var stack = new Stack<PendingNode>();
        stack.Push(new PendingNode(document!.Root, "$"));
        int chunkIndex = 0;
        int rowIndex = 0;
        while (stack.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            AddRows(stack.Pop(), rows, stack);
            if (rows.Count == chunkRows) {
                yield return BuildChunk(source, rows, chunkIndex, rowIndex, includeMarkdown, computeHashes, null);
                rowIndex += rows.Count;
                rows.Clear();
                chunkIndex++;
            }
        }

        if (rows.Count > 0 || chunkIndex == 0) {
            if (rows.Count == 0) rows.Add(new StructuredRow("$", "table", "{}", document.Root));
            yield return BuildChunk(source, rows, chunkIndex, rowIndex, includeMarkdown, computeHashes, null);
        }
    }

    /// <summary>
    /// Emits the row for a value or empty container, or queues the entries of a container in document order.
    /// </summary>
    private static void AddRows(PendingNode pending, List<StructuredRow> rows, Stack<PendingNode> stack) {
        switch (pending.Node) {
            case TomlValue value:
                rows.Add(new StructuredRow(pending.Path, TypeName(value), value.AsString(), value));
                break;
            case TomlArray array:
                if (array.Count == 0) {
                    rows.Add(new StructuredRow(pending.Path, "array", "[]", array));
                    break;
                }
                for (int i = array.Count - 1; i >= 0; i--) {
                    stack.Push(new PendingNode(array[i], pending.Path + "[" + i.ToString(CultureInfo.InvariantCulture) + "]"));
                }
                break;
            case TomlTableArray tables:
                for (int i = tables.Count - 1; i >= 0; i--) {
                    stack.Push(new PendingNode(tables[i], pending.Path + "[" + i.ToString(CultureInfo.InvariantCulture) + "]"));
                }
                break;
            case TomlTable table:
                if (table.Count == 0) {
                    if (pending.Path != "$") rows.Add(new StructuredRow(pending.Path, "table", "{}", table));
                    break;
                }
                var entries = table.ToList();
                for (int i = entries.Count - 1; i >= 0; i--) {
                    stack.Push(new PendingNode(entries[i].Value, AppendKeyPath(pending.Path, entries[i].Key)));
                }
                break;
        }
    }

    private static string TypeName(TomlValue value) {
        switch (value.Kind) {
            case TomlNodeKind.String: return "string";
            case TomlNodeKind.Integer: return "integer";
            case TomlNodeKind.Float: return "float";
            case TomlNodeKind.Boolean: return "boolean";
        }
        return ((TomlDateTime)value.Value).Kind switch {
            TomlDateTimeKind.OffsetDateTime => "datetime",
            TomlDateTimeKind.LocalDateTime => "datetime-local",
            TomlDateTimeKind.LocalDate => "date-local",
            _ => "time-local"
        };
    }

    private static string AppendKeyPath(string path, string keyText) {
        if (IsSimplePathIdentifier(keyText)) {
            return path + "." + keyText;
        }

        return path + "[\"" + EscapePathString(keyText) + "\"]";
    }

    private static TomlLoadOptions BuildLoadOptions(ReaderTomlOptions? readOptions, long? maxInputBytes) {
        var options = CopyLoadOptions(readOptions?.LoadOptions) ?? TomlLoadOptions.UntrustedDefaults;
        if (readOptions != null) {
            if (readOptions.MaxDepth < 1 || readOptions.MaxNodes < 1 || readOptions.MaxScalarLength < 1) {
                throw new ArgumentOutOfRangeException(nameof(readOptions), "TOML parser limits must be positive.");
            }

            if (readOptions.MaxDepth is int maxDepth) options.MaxDepth = maxDepth;
            if (readOptions.MaxNodes is int maxNodes) options.MaxNodes = maxNodes;
            if (readOptions.MaxScalarLength is int maxScalarLength) options.MaxScalarLength = maxScalarLength;
        }

        if (maxInputBytes is > 0 && (options.MaxInputBytes > maxInputBytes)) {
            options.MaxInputBytes = maxInputBytes.Value;
        }

        return options;
    }

    internal static TomlLoadOptions? CopyLoadOptions(TomlLoadOptions? options) {
        if (options == null) return null;

        return new TomlLoadOptions {
            MaxDepth = options.MaxDepth,
            MaxNodes = options.MaxNodes,
            MaxScalarLength = options.MaxScalarLength,
            MaxInputBytes = options.MaxInputBytes
        };
    }

    private static ReaderChunk BuildChunk(
        ReaderSource source,
        List<StructuredRow> rows,
        int chunkIndex,
        int rowIndex,
        bool includeMarkdown,
        bool computeHashes,
        string[]? warnings) {
        var tableRows = new IReadOnlyList<string>[rows.Count];
        int startLine = int.MaxValue;
        int endLine = 0;
        for (int i = 0; i < rows.Count; i++) {
            var row = rows[i];
            tableRows[i] = new[] { row.Path, row.Type, row.Value };
            // Values added by editing have no line; loaded rows always do.
            if (row.Location.Start.Line > 0) startLine = Math.Min(startLine, row.Location.Start.Line);
            endLine = Math.Max(endLine, row.Location.End.Line);
        }

        var table = new ReaderTable {
            Title = Path.GetFileName(source.Path),
            Columns = Columns,
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(Columns, tableRows),
            Rows = tableRows,
            TotalRowCount = rows.Count,
            Truncated = false
        };

        return source.Enrich(new ReaderChunk {
            Id = "toml-" + chunkIndex.ToString("D4", CultureInfo.InvariantCulture),
            Kind = ReaderInputKind.Toml,
            Location = new ReaderLocation {
                Path = source.Path,
                BlockIndex = chunkIndex,
                SourceBlockIndex = rowIndex,
                StartLine = startLine == int.MaxValue ? null : startLine,
                EndLine = endLine == 0 ? null : endLine
            },
            Text = BuildPlain(rows),
            Markdown = includeMarkdown ? BuildMarkdown(rows) : null,
            Tables = new[] { table },
            Warnings = warnings
        }, computeHashes);
    }

    private static ReaderChunk BuildWarningChunk(string path, string id, string warning) {
        return new ReaderChunk {
            Id = id,
            Kind = ReaderInputKind.Toml,
            Location = new ReaderLocation { Path = path },
            Text = warning,
            Warnings = new[] { warning }
        };
    }

    private static string BuildPlain(IReadOnlyList<StructuredRow> rows) {
        var sb = new StringBuilder();
        sb.AppendLine("Path | Type | Value");
        foreach (var row in rows) {
            sb.Append(row.Path);
            sb.Append(" | ");
            sb.Append(row.Type);
            sb.Append(" | ");
            sb.AppendLine(EscapePlainValue(row.Value));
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
        return EscapePlainValue(value)
            .Replace("\\", "\\\\")
            .Replace("|", "\\|");
    }

    private static string EscapePlainValue(string value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;

        var sb = new StringBuilder(value.Length + 8);
        foreach (var ch in value) {
            switch (ch) {
                case '\r':
                    break;
                case '\n':
                    sb.Append("\\n");
                    break;
                case '\t':
                    sb.Append("\\t");
                    break;
                default:
                    sb.Append(ch);
                    break;
            }
        }

        return sb.ToString();
    }

    private static bool IsSimplePathIdentifier(string value) {
        if (string.IsNullOrEmpty(value)) return false;

        if (!IsIdentifierStart(value[0])) return false;

        for (int i = 1; i < value.Length; i++) {
            if (!IsIdentifierPart(value[i])) {
                return false;
            }
        }

        return true;
    }

    private static bool IsIdentifierStart(char ch) {
        return ch == '_' || char.IsLetter(ch);
    }

    private static bool IsIdentifierPart(char ch) {
        return ch == '_' || char.IsLetterOrDigit(ch);
    }

    private static string EscapePathString(string value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;

        var sb = new StringBuilder(value.Length + 4);
        foreach (var ch in value) {
            switch (ch) {
                case '\\':
                    sb.Append("\\\\");
                    break;
                case '"':
                    sb.Append("\\\"");
                    break;
                case '\b':
                    sb.Append("\\b");
                    break;
                case '\f':
                    sb.Append("\\f");
                    break;
                case '\n':
                    sb.Append("\\n");
                    break;
                case '\r':
                    sb.Append("\\r");
                    break;
                case '\t':
                    sb.Append("\\t");
                    break;
                default:
                    if (char.IsControl(ch)) {
                        sb.Append("\\u");
                        sb.Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                    } else {
                        sb.Append(ch);
                    }

                    break;
            }
        }

        return sb.ToString();
    }

    private readonly struct PendingNode {
        public PendingNode(TomlNode node, string path) {
            Node = node;
            Path = path;
        }

        public TomlNode Node { get; }

        public string Path { get; }
    }

    private sealed class StructuredRow {
        public StructuredRow(string path, string type, string value, TomlNode location) {
            Path = path;
            Type = type;
            Value = value;
            Location = location;
        }

        public string Path { get; }

        public string Type { get; }

        public string Value { get; }

        public TomlNode Location { get; }
    }
}
