using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Reads Thunderbird summary (<c>.msf</c>) files, the Mork databases Thunderbird keeps next to each mbox folder.
/// The reader is read-only and bounded by <see cref="ThunderbirdSummaryReaderOptions"/>; malformed data raises
/// <see cref="ThunderbirdSummaryFormatException"/> with the byte offset and line.
/// </summary>
public static class ThunderbirdSummaryReader {
    /// <summary>Reads a summary file.</summary>
    public static ThunderbirdSummary Read(string path, ThunderbirdSummaryReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return Read(stream, options, cancellationToken);
    }

    /// <summary>Reads a summary from a stream. The stream is read to its end and not disposed.</summary>
    public static ThunderbirdSummary Read(Stream stream, ThunderbirdSummaryReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ThunderbirdSummaryReaderOptions effective = options ?? ThunderbirdSummaryReaderOptions.Default;
        byte[] data = ReadBounded(stream, effective.MaxInputBytes, cancellationToken);
        var diagnostics = new List<EmailStoreDiagnostic>();
        var parser = new MorkParser(data, effective, diagnostics);
        parser.Parse(cancellationToken);
        return Project(parser, diagnostics, effective, cancellationToken);
    }

    internal static ThunderbirdSummary Project(MorkParser parser, List<EmailStoreDiagnostic> diagnostics,
        ThunderbirdSummaryReaderOptions options, CancellationToken cancellationToken) {
        var tables = new List<ThunderbirdSummaryTable>(parser.Tables.Count);
        ThunderbirdSummaryTable? messageTable = null;
        ThunderbirdSummaryTable? folderTable = null;
        foreach (MorkTable table in parser.Tables) {
            cancellationToken.ThrowIfCancellationRequested();
            var rows = new List<ThunderbirdSummaryRow>();
            foreach (MorkKey key in table.Rows) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!parser.Rows.TryGetValue(key, out MorkRow? row)) continue;
                rows.Add(new ThunderbirdSummaryRow(row.Key.Id, row.Key.Scope,
                    new Dictionary<string, string>(row.Cells, StringComparer.Ordinal)));
            }
            var projected = new ThunderbirdSummaryTable(table.Key.Id, table.Key.Scope, table.Kind, rows);
            tables.Add(projected);
            if (messageTable == null && table.Kind == ThunderbirdSummary.MessageTableKind) messageTable = projected;
            if (folderTable == null && table.Kind == ThunderbirdSummary.FolderInfoTableKind) folderTable = projected;
        }

        IEnumerable<ThunderbirdSummaryRow> messageRows = messageTable?.Rows ??
            parser.Rows.Values.Where(static row => row.Key.Scope == ThunderbirdSummary.MessageRowScope)
                .Select(static row => new ThunderbirdSummaryRow(row.Key.Id, row.Key.Scope, row.Cells));
        var messages = new List<ThunderbirdSummaryMessage>();
        var decodeDiagnostics = new List<EmailDiagnostic>();
        foreach (ThunderbirdSummaryRow row in messageRows) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!uint.TryParse(row.Id, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint key)) {
                AddDiagnostic(diagnostics, options, new EmailStoreDiagnostic("THUNDERBIRD_SUMMARY_MESSAGE_KEY_INVALID",
                    "A message row identifier is not a 32-bit message key; the row was skipped.",
                    EmailStoreDiagnosticSeverity.Warning, "row/" + row.Id));
                continue;
            }
            messages.Add(new ThunderbirdSummaryMessage(key, row.Cells, decodeDiagnostics));
            // Flush per message so header warnings never grow past the diagnostic bound on a large summary.
            foreach (EmailDiagnostic diagnostic in decodeDiagnostics) {
                AddDiagnostic(diagnostics, options, new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message,
                    EmailStoreDiagnosticSeverity.Warning, diagnostic.Location));
            }
            decodeDiagnostics.Clear();
        }

        ThunderbirdSummaryFolderInfo? folderInfo = folderTable != null && folderTable.Rows.Count > 0
            ? new ThunderbirdSummaryFolderInfo(folderTable.Rows[0].Cells)
            : null;
        if (messageTable == null && messages.Count == 0 && folderInfo == null) {
            AddDiagnostic(diagnostics, options, new EmailStoreDiagnostic("THUNDERBIRD_SUMMARY_NO_MESSAGE_TABLE",
                "The Mork data has no Thunderbird message or folder-info table.",
                EmailStoreDiagnosticSeverity.Information, null));
        }
        return new ThunderbirdSummary(folderInfo, messages, tables, diagnostics);
    }

    private static void AddDiagnostic(List<EmailStoreDiagnostic> diagnostics, ThunderbirdSummaryReaderOptions options,
        EmailStoreDiagnostic diagnostic) {
        if (diagnostics.Count < options.MaxDiagnostics) diagnostics.Add(diagnostic);
    }

    private static byte[] ReadBounded(Stream stream, long maxBytes, CancellationToken cancellationToken) {
        if (stream.CanSeek) {
            long remaining = stream.Length - stream.Position;
            if (remaining > maxBytes) {
                throw new EmailStoreLimitExceededException(nameof(ThunderbirdSummaryReaderOptions.MaxInputBytes),
                    remaining, maxBytes);
            }
        }
        using var buffer = new MemoryStream();
        byte[] chunk = new byte[81920];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(chunk, 0, chunk.Length);
            if (read == 0) break;
            if (buffer.Length + read > maxBytes) {
                throw new EmailStoreLimitExceededException(nameof(ThunderbirdSummaryReaderOptions.MaxInputBytes),
                    buffer.Length + read, maxBytes);
            }
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }
}
