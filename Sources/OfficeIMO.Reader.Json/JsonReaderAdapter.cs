namespace OfficeIMO.Reader.Json;

/// <summary>
/// JSON ingestion helpers for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static class JsonReaderAdapter {
    /// <summary>
    /// Reads JSON content from a path with AST-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string path, ReaderOptions? readerOptions = null, ReaderJsonOptions? jsonOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        ReaderInputLimits.EnforceFileSize(path, effectiveReaderOptions.MaxInputBytes);

        var source = BuildSourceMetadataFromPath(path, effectiveReaderOptions.ComputeHashes);

        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        foreach (var chunk in Read(fs, source, effectiveReaderOptions, jsonOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    /// <summary>
    /// Reads JSON content from a stream with AST-aware chunking.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream stream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderJsonOptions? jsonOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var options = Normalize(jsonOptions);
        var sourcePath = BuildLogicalSourcePath(sourceName, "document.json");
        return Read(stream, BuildSourceMetadataFromLogicalStream(stream, sourcePath, effectiveReaderOptions, cancellationToken), effectiveReaderOptions, options, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> Read(Stream stream, SourceMetadata source, ReaderOptions effectiveReaderOptions, ReaderJsonOptions? jsonOptions, CancellationToken cancellationToken) {
        var options = Normalize(jsonOptions);
        var sourcePath = source.Path;

        var parseStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            effectiveReaderOptions.MaxInputBytes,
            inputLimitProbe: null,
            cancellationToken,
            out var ownsParseStream);
        UpdateSourceMetadataFromSeekableStream(source, parseStream, effectiveReaderOptions.ComputeHashes);

        long start = parseStream.Position;
        List<StructuredRow>? rows = null;
        var warnings = new List<string>();
        string? parseError = null;
        try {
            try {
                ReadOnlyMemory<byte> json = ReadUtf8Payload(parseStream, cancellationToken);
                rows = ReadRows(json, sourcePath, options, warnings, cancellationToken);
            } catch (Exception ex) when (ex is not OperationCanceledException && !ReaderLimit.IsTerminal(ex)) {
                parseError = "JSON parse error: " + ex.GetType().Name + ".";
            }

            if (parseError != null) {
                yield return EnrichChunk(BuildWarningChunk(sourcePath, "json-warning-0000", parseError), source, effectiveReaderOptions.ComputeHashes);
                parseStream.Position = start;
                foreach (ReaderChunk chunk in TextReaderAdapter.ReadUnparsed(parseStream, sourcePath, ReaderInputKind.Json, "json", effectiveReaderOptions, cancellationToken)) {
                    yield return EnrichChunk(chunk, source, effectiveReaderOptions.ComputeHashes);
                }
                yield break;
            }

            foreach (var chunk in BuildStructuredChunks(source, rows!, options, effectiveReaderOptions.ComputeHashes, cancellationToken)) {
                if (warnings.Count > 0) {
                    chunk.Warnings = warnings.ToArray();
                    warnings.Clear();
                }
                yield return chunk;
            }
        } finally {
            if (ownsParseStream) {
                parseStream.Dispose();
            }
        }
    }

    private static List<StructuredRow> ReadRows(ReadOnlyMemory<byte> json, string sourcePath, ReaderJsonOptions options,
        List<string> warnings, CancellationToken cancellationToken) {
        var rows = new List<StructuredRow>(capacity: 1024);
        string extension = TryGetExtension(sourcePath);
        bool declaredLines = extension.Equals(".jsonl", StringComparison.OrdinalIgnoreCase) ||
                             extension.Equals(".ndjson", StringComparison.OrdinalIgnoreCase);
        if (declaredLines && TryReadLines(json, minimumRecords: 1, keepDamagedFirst: false, rows, options, warnings, cancellationToken)) return rows;
        try {
            int nodes = 0;
            ReadValue(json, "$", rows, ref nodes, options, cancellationToken);
        } catch (JsonException) {
            // Records on separate lines, saved under a .json name or without one, or a declared file whose first record is damaged. Not an exception filter, which would hide a reached limit.
            if (!TryReadLines(json, minimumRecords: declaredLines ? 1 : 2, keepDamagedFirst: declaredLines, rows, options, warnings, cancellationToken)) throw;
        }
        return rows;
    }

    /// <summary>
    /// Reads JSON Lines as an array of records. A line that is not a complete value stays in the result
    /// as text, so one damaged record does not hide the others. The first line has to be complete unless the caller keeps it.
    /// </summary>
    private static bool TryReadLines(ReadOnlyMemory<byte> json, int minimumRecords, bool keepDamagedFirst, List<StructuredRow> rows, ReaderJsonOptions options,
        List<string> warnings, CancellationToken cancellationToken) {
        rows.Clear();
        int nodes = 0;
        int records = 0;
        int valid = 0;
        int lineNumber = 0;
        int invalid = 0;
        int firstInvalidLine = 0;
        while (json.Length > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            lineNumber++;
            int end = json.Span.IndexOf((byte)'\n');
            ReadOnlyMemory<byte> line = end < 0 ? json : json.Slice(0, end);
            json = end < 0 ? ReadOnlyMemory<byte>.Empty : json.Slice(end + 1);
            if (IsBlank(line.Span)) continue;
            string path = "$[" + records.ToString(CultureInfo.InvariantCulture) + "]";
            records++;
            int rowCount = rows.Count;
            int nodeCount = nodes;
            try {
                ReadValue(line, path, rows, ref nodes, options, cancellationToken);
                valid++;
            } catch (JsonException) {
                if (records == 1 && !keepDamagedFirst) return false;
                rows.RemoveRange(rowCount, rows.Count - rowCount);
                nodes = nodeCount;
                string text = Encoding.UTF8.GetString(line.ToArray()).Trim();
                if (text.Length > options.MaxScalarLength) throw ReaderLimit.Exceeded(nameof(ReaderJsonOptions.MaxScalarLength), options.MaxScalarLength);
                CountNode(ref nodes, options.MaxNodes);
                rows.Add(new StructuredRow(path, "invalid", text));
                if (invalid++ == 0) firstInvalidLine = lineNumber;
            }
        }
        if (valid < minimumRecords) return false;
        if (invalid > 0) {
            warnings.Add(invalid.ToString(CultureInfo.InvariantCulture) + " JSON Lines record(s) are not valid JSON and were kept as text, the first on line " +
                firstInvalidLine.ToString(CultureInfo.InvariantCulture) + ".");
        }
        return true;
    }

    private static bool IsBlank(ReadOnlySpan<byte> line) {
        foreach (byte value in line) if (value is not ((byte)' ' or (byte)'\t' or (byte)'\r')) return false;
        return true;
    }

    private static string TryGetExtension(string path) {
        try {
            return Path.GetExtension(path) ?? string.Empty;
        } catch (ArgumentException) {
            return string.Empty;
        }
    }

    private static void ReadValue(ReadOnlyMemory<byte> json, string path, List<StructuredRow> rows, ref int nodes,
        ReaderJsonOptions options, CancellationToken cancellationToken) {
        try {
            EnforceLimits(json, options, ref nodes, cancellationToken);
            using JsonDocument document = JsonDocument.Parse(json, new JsonDocumentOptions {
                AllowTrailingCommas = true,
                CommentHandling = JsonCommentHandling.Skip,
                MaxDepth = options.MaxDepth
            });
            TraverseJson(document.RootElement, path, rows, cancellationToken);
        } catch (InvalidOperationException exception) {
            // The tokenizer accepts strings with invalid UTF-8 or half a surrogate pair, and only decoding them fails.
            throw new JsonException("A string cannot be decoded.", exception);
        }
    }

    private static IEnumerable<ReaderChunk> BuildStructuredChunks(
        SourceMetadata source,
        IReadOnlyList<StructuredRow> rows,
        ReaderJsonOptions options,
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
                Id = "json-" + chunkIndex.ToString("D4", CultureInfo.InvariantCulture),
                Kind = ReaderInputKind.Json,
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

    private static ReadOnlyMemory<byte> ReadUtf8Payload(Stream stream, CancellationToken cancellationToken) {
        long remaining = stream.Length - stream.Position;
        if (remaining > int.MaxValue) throw ReaderLimit.Exceeded("MaxInputBytes", int.MaxValue);

        if (ReaderInputLimits.TryGetOwnedSnapshotMemory(stream, out ReadOnlyMemory<byte> snapshot)) {
            cancellationToken.ThrowIfCancellationRequested();
            ReadOnlyMemory<byte> payload = snapshot.Slice((int)stream.Position);
            stream.Position = stream.Length;
            return SkipUtf8Bom(payload);
        }

        var buffer = new byte[(int)remaining];
        int offset = 0;
        while (offset < buffer.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(buffer, offset, Math.Min(81_920, buffer.Length - offset));
            if (read == 0) break;
            offset += read;
        }

        return SkipUtf8Bom(new ReadOnlyMemory<byte>(buffer, 0, offset));
    }

    private static ReadOnlyMemory<byte> SkipUtf8Bom(ReadOnlyMemory<byte> payload) {
        ReadOnlySpan<byte> bytes = payload.Span;
        return bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF
            ? payload.Slice(3) : payload;
    }

    /// <summary>
    /// Checks depth, value count and scalar length in one forward pass, before the document is built.
    /// Syntax errors surface as <see cref="JsonException"/> and become the usual parse warning.
    /// </summary>
    private static void EnforceLimits(ReadOnlyMemory<byte> json, ReaderJsonOptions options, ref int nodes, CancellationToken cancellationToken) {
        var reader = new Utf8JsonReader(json.Span, new JsonReaderOptions {
            AllowTrailingCommas = true,
            CommentHandling = JsonCommentHandling.Skip,
            // One level of headroom so the adapter, not the tokenizer, reports the configured depth.
            MaxDepth = options.MaxDepth == int.MaxValue ? int.MaxValue : options.MaxDepth + 1
        });
        int depth = 0;
        int tokens = 0;
        while (reader.Read()) {
            if ((++tokens & 0x3FF) == 0) cancellationToken.ThrowIfCancellationRequested();
            switch (reader.TokenType) {
                case JsonTokenType.StartObject:
                case JsonTokenType.StartArray:
                    if (++depth > options.MaxDepth) throw ReaderLimit.Exceeded(nameof(ReaderJsonOptions.MaxDepth), options.MaxDepth);
                    CountNode(ref nodes, options.MaxNodes);
                    break;
                case JsonTokenType.EndObject:
                case JsonTokenType.EndArray:
                    depth--;
                    break;
                case JsonTokenType.PropertyName:
                    CheckScalarLength(ref reader, options.MaxScalarLength);
                    break;
                case JsonTokenType.String:
                case JsonTokenType.Number:
                    CheckScalarLength(ref reader, options.MaxScalarLength);
                    CountNode(ref nodes, options.MaxNodes);
                    break;
                case JsonTokenType.True:
                case JsonTokenType.False:
                case JsonTokenType.Null:
                    CountNode(ref nodes, options.MaxNodes);
                    break;
            }
        }
    }

    private static void CountNode(ref int nodes, int maxNodes) {
        if (++nodes > maxNodes) throw ReaderLimit.Exceeded(nameof(ReaderJsonOptions.MaxNodes), maxNodes);
    }

    private static void CheckScalarLength(ref Utf8JsonReader reader, int maxScalarLength) {
        // UTF-8 and escape sequences never decode to more UTF-16 units than source bytes, so short tokens need no decoding.
        if (reader.ValueSpan.Length <= maxScalarLength) return;
        int length = reader.TokenType == JsonTokenType.Number ? reader.ValueSpan.Length : reader.GetString()!.Length;
        if (length > maxScalarLength) throw ReaderLimit.Exceeded(nameof(ReaderJsonOptions.MaxScalarLength), maxScalarLength);
    }

    private static void TraverseJson(
        JsonElement element,
        string path,
        List<StructuredRow> rows,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();

        switch (element.ValueKind) {
            case JsonValueKind.Object:
                if (!element.EnumerateObject().Any()) {
                    rows.Add(new StructuredRow(path, "object", "{}"));
                }

                foreach (var property in element.EnumerateObject()) {
                    var childPath = AppendPropertyPath(path, property.Name);
                    TraverseJson(property.Value, childPath, rows, cancellationToken);
                }

                break;
            case JsonValueKind.Array:
                if (element.GetArrayLength() == 0) {
                    rows.Add(new StructuredRow(path, "array", "[]"));
                }

                int index = 0;
                foreach (var child in element.EnumerateArray()) {
                    var childPath = path + "[" + index.ToString(CultureInfo.InvariantCulture) + "]";
                    TraverseJson(child, childPath, rows, cancellationToken);
                    index++;
                }

                break;
            case JsonValueKind.String:
                rows.Add(new StructuredRow(path, "string", element.GetString() ?? string.Empty));
                break;
            case JsonValueKind.Number:
                rows.Add(new StructuredRow(path, "number", element.GetRawText()));
                break;
            case JsonValueKind.True:
            case JsonValueKind.False:
                rows.Add(new StructuredRow(path, "boolean", element.GetRawText()));
                break;
            case JsonValueKind.Null:
                rows.Add(new StructuredRow(path, "null", "null"));
                break;
            default:
                rows.Add(new StructuredRow(path, "value", element.GetRawText()));
                break;
        }
    }

    private static ReaderChunk BuildWarningChunk(string path, string id, string warning) {
        return new ReaderChunk {
            Id = id,
            Kind = ReaderInputKind.Json,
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

    private static ReaderJsonOptions Normalize(ReaderJsonOptions? options) {
        var source = options ?? new ReaderJsonOptions();

        var normalized = new ReaderJsonOptions {
            ChunkRows = source.ChunkRows,
            MaxDepth = source.MaxDepth,
            MaxNodes = source.MaxNodes,
            MaxScalarLength = source.MaxScalarLength,
            IncludeMarkdown = source.IncludeMarkdown
        };

        if (normalized.ChunkRows < 1) normalized.ChunkRows = 1;
        if (normalized.MaxDepth < 1 || normalized.MaxNodes < 1 || normalized.MaxScalarLength < 1)
            throw new ArgumentOutOfRangeException(nameof(options), "JSON parser limits must be positive.");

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

    private static string AppendPropertyPath(string path, string propertyName) {
        if (IsSimpleJsonPathIdentifier(propertyName)) {
            return path == "$"
                ? "$." + propertyName
                : path + "." + propertyName;
        }

        return path + "[\"" + EscapeJsonPathString(propertyName) + "\"]";
    }

    private static bool IsSimpleJsonPathIdentifier(string propertyName) {
        if (string.IsNullOrEmpty(propertyName)) return false;

        if (!IsIdentifierStart(propertyName[0])) return false;

        for (int i = 1; i < propertyName.Length; i++) {
            if (!IsIdentifierPart(propertyName[i])) {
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

    private static string EscapeJsonPathString(string value) {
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

    private static SourceMetadata BuildSourceMetadataFromLogicalStream(Stream stream, string sourcePath, ReaderOptions options, CancellationToken cancellationToken) {
        return new SourceMetadata {
            Path = sourcePath,
            SourceId = BuildSourceId(sourcePath)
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
