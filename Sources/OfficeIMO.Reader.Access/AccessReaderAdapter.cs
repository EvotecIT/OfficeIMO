using System.Globalization;
using System.Text;
using OfficeIMO.Access;

namespace OfficeIMO.Reader.Access;

internal static class AccessReaderAdapter {
    private const string Handler = OfficeDocumentReaderBuilderAccessExtensions.HandlerId;

    internal static OfficeDocumentReadResult Project(ReaderAdapterInputSnapshot input, ReaderOptions reader,
        ReaderAccessOptions options, CancellationToken token) {
        bool tablesOnly = options.TableNames.Count != 0 && options.ObjectNames.Count == 0;
        var load = new AccessLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            TableNames = tablesOnly ? options.TableNames : null,
            DecodeApplicationObjects = !tablesOnly,
            // Permit one lookahead so the aggregate reader guard owns the reported limit.
            MaxRows = (long)options.MaxRows + 1
        };
        using var buffer = new MemoryStream(input.Bytes, writable: false);
        using var document = AccessDocument.Load(buffer, load, token);
        var chunks = new List<ReaderChunk>();
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        var budget = new ProjectionBudget(reader, options);
        var inventory = document.Audit(token);
        foreach (string code in inventory.DiagnosticCodes)
            Warn(code, "Access inspection reported a limitation. Inspect the database for details.", OfficeDocumentDiagnosticCategory.Parsing);
        if (document.CatalogStatus != AccessCatalogStatus.Decoded) {
            Warn("access.catalog.not-decoded", "The Access catalog was not decoded. No rows were extracted.");
        } else {
            if (!tablesOnly) {
                var wanted = new HashSet<string>(options.ObjectNames, StringComparer.OrdinalIgnoreCase);
                var matched = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var item in inventory.Objects) {
                    token.ThrowIfCancellationRequested();
                    if (wanted.Count != 0 && !wanted.Contains(item.Name)) continue;
                    matched.Add(item.Name);
                    var text = string.Join("\t", item.Kind, item.Name, item.Availability);
                    budget.Reserve(text.Length);
                    Emit(new ReaderChunk {
                        Text = text, Location = new ReaderLocation { HeadingPath = item.Name, SourceBlockKind = item.Kind }
                    });
                }
                if (!matched.IsSupersetOf(wanted)) Warn("access.selection.missing", "A selected object was absent or unavailable.");
            }
            int tableIndex = 0;
            foreach (string name in options.TableNames) {
                token.ThrowIfCancellationRequested();
                var table = document.Tables.FirstOrDefault(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, name));
                if (table == null || table.IsLinked || table.IsSystem) {
                    Warn("access.table.unavailable", "A selected table was absent, linked or unavailable.");
                    continue;
                }
                foreach (var chunk in ProjectTable(table, tableIndex++, reader, budget, token)) Emit(chunk);
            }
        }
        var result = DocumentReaderEngine.CreateDocumentResult(chunks, ReaderInputKind.Access, input.Source, new[] { Handler });
        result.Diagnostics = result.Diagnostics.Concat(diagnostics).ToArray();
        return result;

        void Emit(ReaderChunk chunk) {
            budget.CheckChunks(chunks.Count + 1);
            chunk.Kind = ReaderInputKind.Access;
            chunk.Id = "access-" + chunks.Count.ToString("D5", CultureInfo.InvariantCulture);
            chunk.Location.BlockIndex = chunks.Count;
            chunks.Add(DocumentReaderEngine.ApplyAdapterSource(chunk, input, reader.ComputeHashes));
        }

        void Warn(string code, string message, OfficeDocumentDiagnosticCategory category = OfficeDocumentDiagnosticCategory.Content) => diagnostics.Add(new OfficeDocumentDiagnostic {
            Code = code, Message = message, Source = Handler,
            Category = category, Severity = OfficeDiagnosticSeverity.Warning,
            IsRecoverable = true, Location = new ReaderLocation { Path = input.Source.Path }
        });
    }

    private static IEnumerable<ReaderChunk> ProjectTable(AccessTable table, int tableIndex, ReaderOptions reader,
        ProjectionBudget budget, CancellationToken token) {
        string[] columns = table.Columns.Select(c => c.Name).ToArray();
        string header = string.Join("\t", columns) + "\n";
        int size = Math.Min(1000, Math.Max(1, reader.MaxTableRows));
        using var cursor = table.OpenDataReader(token);
        int start = 0;
        bool more = cursor.Read();
        do {
            var rows = new List<IReadOnlyList<string>>();
            var warnings = new SortedSet<string>(StringComparer.Ordinal);
            var text = new StringBuilder(header);
            budget.Reserve(header.Length);
            while (more && rows.Count < size) {
                token.ThrowIfCancellationRequested();
                budget.TakeRow();
                var values = new string[columns.Length];
                for (int i = 0; i < columns.Length; i++) {
                    if (cursor.IsDBNull(i)) {
                        values[i] = "";
                        warnings.Add("Null values are represented as empty text.");
                    } else if (table.Columns[i].DataType is AccessDataType.Binary or AccessDataType.Complex or AccessDataType.Unknown) {
                        values[i] = "";
                        warnings.Add("Binary, complex and opaque field payloads are omitted.");
                    } else {
                        object value = cursor.GetValue(i);
                        if (value is AccessOpaqueValue) warnings.Add("Opaque field payloads are omitted.");
                        values[i] = Scalar(value);
                    }
                    budget.Reserve(values[i].Length + 1L);
                    text.Append(values[i]).Append(i == columns.Length - 1 ? '\n' : '\t');
                }
                rows.Add(values);
                more = cursor.Read();
            }
            var location = new ReaderLocation {
                TableIndex = tableIndex, SourceBlockIndex = start, HeadingPath = table.Name, SourceBlockKind = "table"
            };
            var projected = new ReaderTable {
                Title = table.Name, Kind = "access", Location = location, Columns = columns, Rows = rows.ToArray(),
                GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, static _ => true),
                TotalRowCount = rows.Count, ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows)
            };
            yield return new ReaderChunk { Text = text.ToString(), Tables = new[] { projected }, Location = location, Warnings = warnings.ToArray() };
            start = checked(start + rows.Count);
        } while (more);
    }

    private static string Scalar(object value) => value switch {
        string text => text,
        DateTime date => date.ToString("O", CultureInfo.InvariantCulture),
        bool flag => flag ? "true" : "false",
        double number => OfficeRoundTripNumberText.Format(number, CultureInfo.InvariantCulture),
        float number => OfficeRoundTripNumberText.Format(number, CultureInfo.InvariantCulture),
        Guid id => id.ToString("D"),
        IFormattable scalar => scalar.ToString(null, CultureInfo.InvariantCulture) ?? "",
        AccessOpaqueValue => "",
        _ => throw new NotSupportedException("The selected Access field has no scalar projection.")
    };

    private sealed class ProjectionBudget {
        private readonly long _characters, _chunks;
        private readonly int _rows;
        private long _used, _read;
        internal ProjectionBudget(ReaderOptions reader, ReaderAccessOptions options) {
            _characters = Math.Min(options.MaxCharacters, reader.ResourceLimits?.MaxChunkCharacters ?? long.MaxValue);
            _chunks = Math.Min(50000, reader.ResourceLimits?.MaxChunks ?? long.MaxValue);
            _rows = options.MaxRows;
        }
        internal void CheckChunks(int count) {
            if (count > _chunks) throw ReaderLimit.Exceeded("MaxChunks", _chunks);
        }
        internal void TakeRow() {
            if (++_read > _rows) throw ReaderLimit.Exceeded("MaxRows", _rows);
        }
        internal void Reserve(long amount) {
            if ((_used += amount) > _characters) throw ReaderLimit.Exceeded("MaxChunkCharacters", _characters);
        }
    }
}
