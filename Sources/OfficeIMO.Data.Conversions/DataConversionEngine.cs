using OfficeIMO.Core.Internal;
using OfficeIMO.Json;

namespace OfficeIMO.Data.Conversions;

/// <summary>Opens sources and sinks by format and runs one conversion.</summary>
internal static class DataConversionEngine {
    /// <summary>Converts a stream between two hub formats.</summary>
    public static OfficeConversionReport Convert(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions? options, CancellationToken cancellationToken = default) {
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (output == null) throw new ArgumentNullException(nameof(output));
        var context = new DataConversionContext(Normalize(options, target), cancellationToken);
        DataConversionOptions effective = context.Options;
        return Write(output, effective, cancellationToken, limited => Convert(input, source, limited, target, effective, context, cancellationToken));
    }

    private static OfficeConversionReport Convert(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions effective, DataConversionContext context, CancellationToken cancellationToken) {
        Stream? spooled = null;
        try {
            if (DataFormats.IsTable(target) && DataFormats.IsTable(source)) {
                return CopyTable(input, source == DataFormat.Tsv, output, target == DataFormat.Tsv, context);
            }

            if (DataFormats.IsTable(target) || DataFormats.IsTable(source) || source == DataFormat.Xml) {
                if (!input.CanSeek) {
                    spooled = Spool(input, cancellationToken, source, effective);
                    input = spooled;
                }
            }

            if (DataFormats.IsTable(target)) {
                using StructuredDataReader rows = StructuredDataReader.Create(input, source, effective, owned: null, text: true, cancellationToken);
                return CsvTableOutput.Write(rows, output, DataFormats.Name(source), target == DataFormat.Tsv);
            }

            long? documents = DocumentCount(source);
            if (NeedsDocumentCount(source, target)) {
                if (!input.CanSeek) {
                    spooled = Spool(input, cancellationToken, source, effective);
                    input = spooled;
                }

                documents = CountDocuments(input, source, context);
            }

            using DataEventReader reader = OpenReader(input, source, context);
            using DataEventWriter writer = CreateWriter(output, target, context, documents, source);
            return Run(reader, writer, context, DataFormats.Name(source), DataFormats.Name(target));
        } finally {
            spooled?.Dispose();
        }
    }

    /// <summary>
    /// Re-delimits CSV or TSV: every field is copied as text, so nothing is inferred or reformatted. A TSV target has no
    /// quoting, so a field holding a tab or line break fails the conversion.
    /// </summary>
    private static OfficeConversionReport CopyTable(Stream input, bool tsvSource, Stream output, bool tsvTarget, DataConversionContext context) {
        string source = tsvSource ? "TSV" : "CSV", target = tsvTarget ? "TSV" : "CSV";
        OfficeIMO.Csv.CsvLoadOptions read = context.Options.CsvReader?.Clone()
            ?? OfficeIMO.Csv.CsvProfiles.CreateLoadOptions(tsvSource ? OfficeIMO.Csv.CsvProfile.Tsv : OfficeIMO.Csv.CsvProfile.Strict);
        OfficeIMO.Csv.CsvSaveOptions save = context.Options.CreateCsvSave(tsvTarget);
        read.Schema = null;
        read.InferSchema = false;
        if (!read.HasHeaderRow && read.Headers is null) {
            save.IncludeHeaderRow = false;
        } else if (read.HasHeaderRow && read.Headers is null) {
            // The header is copied as written: blank and repeated names are neither generated nor renamed.
            read.GenerateMissingHeaderNames = false;
            read.DuplicateHeaderBehavior = OfficeIMO.Csv.CsvDuplicateHeaderBehavior.Preserve;
        }

        using OfficeIMO.Csv.CsvDataReader reader = OfficeIMO.Csv.CsvDocument.OpenReader(input, read, cancellationToken: context.CancellationToken);
        CheckColumns(reader.FieldCount, context);
        OfficeConversionReport written = OfficeIMO.Csv.CsvDocument.WriteDataReader(output, reader, save, leaveOpen: true, context.CancellationToken);
        context.ReportSkippedRows(reader.ParseErrors);
        context.ThrowIfLossNotAllowed(source, target);
        return context.CreateReport(source, target).WithAddedDiagnostics(written.Diagnostics);
    }

    /// <summary>Fails a table wider than <see cref="DataConversionOptions.MaxColumns"/>.</summary>
    internal static void CheckColumns(int columns, DataConversionContext context) {
        if (columns <= context.Options.MaxColumns) return;
        throw new OfficeLimitExceededException("data-conversions", nameof(DataConversionOptions.MaxColumns), context.Options.MaxColumns, columns, "The table has " + columns.ToString(CultureInfo.InvariantCulture)
            + " columns, more than MaxColumns (" + context.Options.MaxColumns.ToString(CultureInfo.InvariantCulture) + ").");
    }

    /// <summary>Applies the target's implied settings, such as JSON Lines for a <c>.jsonl</c> target.</summary>
    internal static DataConversionOptions Normalize(DataConversionOptions? options, DataFormat target) {
        if (target == DataFormat.JsonLines && options?.JsonLines != true) {
            DataConversionOptions copy = options?.Clone() ?? new DataConversionOptions();
            copy.JsonLines = true;
            return copy;
        }

        return options ?? new DataConversionOptions();
    }

    /// <summary>
    /// Writes one conversion to a stream, up to <see cref="OfficeOutputOptions.MaxOutputBytes"/>. A seekable stream holds only
    /// the new output, or its old content when the conversion fails.
    /// </summary>
    internal static OfficeConversionReport Write(Stream output, DataConversionOptions options, CancellationToken cancellationToken,
        Func<Stream, OfficeConversionReport> convert) {
        OfficeConversionReport? report = null;
        // A strict conversion can discover loss in the last row, after the writer emitted earlier rows.
        // Seekable output is already protected by OfficeStreamWriter.
        using Stream? pending = options.LossPolicy == OfficeLossPolicy.Fail && !output.CanSeek
            ? OfficeTemporaryFile.Create("officeimo-data-", ".tmp", FileOptions.SequentialScan, out _) : null;
        OfficeStreamWriter.Write(pending ?? output, destination => {
            using var limited = new OfficeLimitedWriteStream(destination, options.MaxOutputBytes, leaveOpen: true, seekable: true);
            report = convert(limited);
            // A workbook provider rewinds a stream it has filled; the output ends where the stream does.
            if (destination.CanSeek) destination.Position = destination.Length;
        }, cancellationToken);
        if (pending != null) OfficeStreamWriter.WriteAll(output, pending, cancellationToken);
        return report!;
    }

    internal static OfficeConversionReport Run(DataEventReader reader, DataEventWriter writer, DataConversionContext context, string source, string target) {
        context.Source = reader;
        DataCopier.Copy(reader, writer);
        context.ThrowIfLossNotAllowed(source, target);
        return context.CreateReport(source, target);
    }

    private static bool NeedsDocumentCount(DataFormat source, DataFormat target) =>
        source == DataFormat.Yaml && target is DataFormat.Json or DataFormat.JsonLines or DataFormat.Xml;

    internal static long? DocumentCount(DataFormat source) => source switch {
        DataFormat.JsonLines => null,
        DataFormat.Yaml => null,
        _ => 1
    };

    internal static long CountDocuments(Stream input, DataFormat source, DataConversionContext context) {
        long start = input.Position;
        try {
            if (source != DataFormat.Yaml) return 1;
            if (context.Options.YamlReader?.MaxInputBytes != null || !LooksUtf8(input, out int preamble)) {
                input.Position = start;
                using var counting = new YamlEventReader(input, new DataConversionContext(context.Options, context.CancellationToken));
                long count = 0;
                while (counting.Read()) {
                    if (counting.TokenType == DataTokenType.StartDocument) count++;
                }

                return count;
            }

            input.Position = start + preamble;
            return YamlDocumentCounter.Count(input, context.CancellationToken);
        } finally {
            input.Position = start;
        }
    }

    // UTF-16 and UTF-32 YAML have a zero byte among the first four (YAML 1.2.2, section 5.2).
    private static bool LooksUtf8(Stream input, out int preamble) {
        var head = new byte[4];
        int read = 0;
        while (read < head.Length) {
            int n = input.Read(head, read, head.Length - read);
            if (n == 0) break;
            read += n;
        }
        preamble = read >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF ? 3 : 0;
        for (int i = 0; i < read; i++) {
            if (head[i] == 0) return false;
        }

        return !(read >= 2 && ((head[0] == 0xFE && head[1] == 0xFF) || (head[0] == 0xFF && head[1] == 0xFE)));
    }

    internal static Stream Spool(Stream input, CancellationToken cancellationToken, DataFormat source, DataConversionOptions? options) {
        long? maxBytes = source switch {
            DataFormat.Yaml => options?.YamlReader?.MaxInputBytes,
            DataFormat.Toml => options?.TomlReader?.MaxInputBytes,
            _ => null
        };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-data-" + Guid.NewGuid().ToString("N") + ".tmp");
        var file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.DeleteOnClose);
        try {
            byte[] buffer = ArrayPool<byte>.Shared.Rent(81920);
            try {
                while (true) {
                    cancellationToken.ThrowIfCancellationRequested();
                    long remaining = (maxBytes ?? long.MaxValue) - file.Position;
                    int read = input.Read(buffer, 0, remaining < buffer.Length ? (int)remaining + 1 : buffer.Length);
                    if (read == 0) break;
                    if (read > remaining) throw new OfficeLimitExceededException(source == DataFormat.Yaml ? OfficeLimitOwners.Yaml : OfficeLimitOwners.Toml, "MaxInputBytes", maxBytes, message: source + " input exceeds MaxInputBytes (" + maxBytes + ").");
                    file.Write(buffer, 0, read);
                }
            } finally {
                ArrayPool<byte>.Shared.Return(buffer);
            }

            file.Position = 0;
            return file;
        } catch {
            file.Dispose();
            throw;
        }
    }

    internal static DataEventReader OpenReader(Stream input, DataFormat format, DataConversionContext context) => format switch {
        DataFormat.Json when context.Options.InputSyntax == JsonSyntax.Json5 => new Json5EventReader(Json5EventReader.Load(input, context), context),
        DataFormat.Json => new JsonEventReader(input, jsonLines: false, context),
        DataFormat.JsonLines => new JsonEventReader(input, jsonLines: true, context),
        DataFormat.Yaml => new YamlEventReader(input, context),
        DataFormat.Xml => XmlEventReader.FromStream(input, context),
        DataFormat.Csv => TableEventReader.OpenCsv(input, context, tsv: false),
        DataFormat.Tsv => TableEventReader.OpenCsv(input, context, tsv: true),
        DataFormat.Toml => new TomlModelEventReader(LoadToml(input, context), context, owned: true),
        _ => throw new NotSupportedException("Reading " + format + " is not supported.")
    };

    internal static DataEventWriter CreateWriter(Stream output, DataFormat format, DataConversionContext context, long? documents, DataFormat source) => format switch {
        DataFormat.Json or DataFormat.JsonLines => new JsonEventWriter(output, documents, context, reportCombined: source == DataFormat.Yaml),
        DataFormat.Xml => XmlEventWriter.Create(output, documents, rootIsNamed: source == DataFormat.Xml, context),
        DataFormat.Yaml => new YamlEventWriter(output, context),
        DataFormat.Toml => new TomlEventWriter(output, context),
        _ => throw new NotSupportedException("Writing " + format + " is not supported.")
    };

    // TOML tables can be defined in any order and must be checked as a whole, so the source is loaded as a document.
    private static OfficeIMO.Toml.TomlDocument LoadToml(Stream input, DataConversionContext context) =>
        OfficeIMO.Toml.TomlDocument.Load(input, context.Options.TomlReader is { } reader ? new OfficeIMO.Toml.TomlLoadOptions(reader) : null);

    /// <summary>Writes through a temporary file next to the target and publishes it only when the conversion succeeds.</summary>
    internal static OfficeConversionReport SaveToPath(string path, DataConversionOptions? options, Func<Stream, OfficeConversionReport> write,
        CancellationToken cancellationToken = default) {
        DataConversionOptions effective = DataConversionOptions.CreateEffective(options);
        // A new file is fine, because JSON is valid in both relaxed syntaxes; an existing one would lose its comments.
        if (effective.FileConflict == OfficeFileConflictPolicy.Replace && OfficeRelaxedJson.WhyNotWritten(path) is { } reason) {
            if (File.Exists(path)) throw new NotSupportedException(reason);
            // Nor may the save replace a file that appears while the data is written.
            effective.FileConflict = OfficeFileConflictPolicy.Fail;
        }

        return OfficeConversionOutput.SaveStreamed(path, effective, write, cancellationToken);
    }
}
