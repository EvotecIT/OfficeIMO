using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>
/// Dependency-light routing engine shared by all modular Reader packages.
/// </summary>
internal static partial class DocumentReaderEngine {
    private static readonly ReaderHandlerRegistrySnapshot EmptyHandlerRegistry =
        new ReaderHandlerRegistry().CaptureSnapshot();

    internal static IReadOnlyList<ReaderHandlerCapability> GetCapabilities(ReaderHandlerRegistrySnapshot snapshot) {
        ArgumentNullException.ThrowIfNull(snapshot);
        return snapshot.Handlers
            .Select(static handler => handler.ToCapability())
            .OrderBy(static capability => capability.Id, StringComparer.Ordinal)
            .ToArray();
    }

    internal static ReaderCapabilityManifest GetCapabilityManifest(ReaderHandlerRegistrySnapshot snapshot) {
        return new ReaderCapabilityManifest {
            SchemaId = ReaderCapabilitySchema.Id,
            SchemaVersion = ReaderCapabilitySchema.Version,
            Handlers = GetCapabilities(snapshot)
        };
    }

    internal static ReaderInputKind DetectKind(string path) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.Length == 0) throw new ArgumentException("Path cannot be empty.", nameof(path));

        string extension = GetRoutingExtension(path);
        if (string.Equals(ReaderLogicalPath.GetFileName(path), "winmail.dat", StringComparison.OrdinalIgnoreCase)) {
            return ReaderInputKind.Email;
        }
        if (extension.Length > 0 && TryResolveCustomHandlerByExtension(extension, out ReaderHandlerDescriptor handler)) {
            return handler.Kind;
        }

        return extension switch {
            ".docx" or ".docm" or ".dotx" or ".dotm" or ".doc" or ".dot" => ReaderInputKind.Word,
            ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlam" or ".xlsb"
                or ".xls" or ".xlt" or ".xla" or ".xlm" or ".xlw" => ReaderInputKind.Excel,
            ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" or ".ppam"
                or ".ppt" or ".pot" or ".pps" or ".ppa" => ReaderInputKind.PowerPoint,
            ".md" or ".markdown" => ReaderInputKind.Markdown,
            ".pdf" => ReaderInputKind.Pdf,
            ".xps" or ".oxps" => ReaderInputKind.Xps,
            ".mdb" or ".accdb" => ReaderInputKind.Access,
            ".chm" => ReaderInputKind.Chm,
            ".djvu" or ".djv" => ReaderInputKind.DjVu,
            ".eml" or ".msg" or ".oft" or ".mbox" or ".mbx" or ".tnef" or ".pst" or ".ost" or ".olm" or ".emlx" or ".nsf" or ".oab" => ReaderInputKind.Email,
            ".ics" or ".ical" or ".ifb" or ".vcs" => ReaderInputKind.Calendar,
            ".vcf" or ".vcard" => ReaderInputKind.VCard,
            ".txt" or ".log" => ReaderInputKind.Text,
            ".csv" or ".tsv" => ReaderInputKind.Csv,
            ".json" or ".jsonc" or ".json5" or ".jsonl" or ".ndjson" => ReaderInputKind.Json,
            ".xml" => ReaderInputKind.Xml,
            ".yml" or ".yaml" => ReaderInputKind.Yaml,
            ".toml" => ReaderInputKind.Toml,
            ".zip" => ReaderInputKind.Zip,
            ".one" or ".onepkg" or ".onetoc2" => ReaderInputKind.OneNote,
            ".rtf" => ReaderInputKind.Rtf,
            ".htm" or ".html" or ".mht" or ".mhtml" or ".xhtml" => ReaderInputKind.Html,
            ".odt" or ".ods" or ".odp" => ReaderInputKind.OpenDocument,
            ".adoc" or ".asc" or ".asciidoc" => ReaderInputKind.AsciiDoc,
            ".tex" => ReaderInputKind.Latex,
            _ => ReaderInputKind.Unknown
        };
    }

    /// <summary>
    /// Parses GitHub-style pipe tables without taking a dependency on a Markdown engine.
    /// Format-specific Markdown readers may provide richer projections.
    /// </summary>
    internal static IReadOnlyList<ReaderTable> ExtractMarkdownTables(
        string markdown,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ReaderOptions effective = NormalizeOptions(options);
        string[] lines = (markdown ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        var tables = new List<ReaderTable>();
        var fence = new ReaderMarkdownFence();
        for (int index = 0; index + 1 < lines.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (fence.Contains(lines[index])) continue;
            string[] headers = SplitPipeRow(lines[index]);
            if (headers.Length == 0 || !IsPipeSeparator(lines[index + 1], headers.Length)) continue;

            var rows = new List<IReadOnlyList<string>>();
            int sourceRows = 0;
            int cursor = index + 2;
            while (cursor < lines.Length) {
                string[] cells = SplitPipeRow(lines[cursor]);
                if (cells.Length == 0) break;
                sourceRows++;
                if (rows.Count < effective.MaxTableRows) {
                    Array.Resize(ref cells, headers.Length);
                    for (int cell = 0; cell < cells.Length; cell++) cells[cell] ??= string.Empty;
                    rows.Add(cells);
                }
                cursor++;
            }

            string[] columns = headers.Select((header, column) => string.IsNullOrWhiteSpace(header)
                ? "Column" + (column + 1).ToString(CultureInfo.InvariantCulture)
                : header).ToArray();
            tables.Add(new ReaderTable {
                Kind = "markdown-table",
                Columns = columns,
                GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, column => !string.IsNullOrWhiteSpace(headers[column])),
                Rows = rows,
                TotalRowCount = sourceRows,
                Truncated = sourceRows > rows.Count,
                ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows),
                Location = new ReaderLocation { StartLine = index + 1, EndLine = Math.Max(index + 2, cursor) }
            });
            index = cursor - 1;
        }
        return tables;
    }

    private static string[] SplitPipeRow(string? line) {
        if (string.IsNullOrWhiteSpace(line) || line!.IndexOf('|') < 0) return Array.Empty<string>();
        string value = line.Trim();
        if (value.StartsWith("|", StringComparison.Ordinal)) value = value.Substring(1);
        if (value.EndsWith("|", StringComparison.Ordinal)) value = value.Substring(0, value.Length - 1);
        return value.Split('|').Select(static cell => cell.Trim()).ToArray();
    }

    private static bool IsPipeSeparator(string? line, int columnCount) {
        string[] cells = SplitPipeRow(line);
        if (cells.Length != columnCount) return false;
        return cells.All(static cell => {
            string value = cell.Trim().Trim(':');
            return value.Length >= 3 && value.All(static ch => ch == '-');
        });
    }

}
