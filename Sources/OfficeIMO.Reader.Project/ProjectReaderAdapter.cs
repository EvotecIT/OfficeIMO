using System.Globalization;
using System.Text;
using OfficeIMO.Project;

namespace OfficeIMO.Reader.Project;

internal static class ProjectReaderAdapter {
    internal static bool RecognizesMpx(Stream stream, string? name, ReaderOptions options, CancellationToken token) {
        if (!stream.CanSeek || !string.Equals(Path.GetExtension(name), ".mpx", StringComparison.OrdinalIgnoreCase)) return false;
        token.ThrowIfCancellationRequested();
        long position = stream.Position;
        try {
            return stream.ReadByte() == 'M' && stream.ReadByte() == 'P' && stream.ReadByte() == 'X' && stream.ReadByte() >= 0;
        } finally { stream.Position = position; }
    }

    private static ProjectLoadOptions Limits(ReaderOptions options) {
        if (options.StrictFormatLimits) {
            var strict = ProjectLoadOptions.UntrustedDefaults;
            strict.MaxInputBytes = Math.Min(strict.MaxInputBytes, options.MaxInputBytes ?? long.MaxValue);
            return strict;
        }
        var limits = new ProjectLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly };
        if (options.MaxInputBytes is not long maximum) return limits;
        // A schedule larger than the default size also holds more records, so those budgets grow with it.
        maximum = Math.Min(maximum, int.MaxValue);
        double growth = Math.Max(1D, maximum / (double)limits.MaxInputBytes);
        limits.MaxInputBytes = maximum;
        // MPX text is counted in bytes against the character limit.
        limits.MaxXmlCharacters = Math.Max(limits.MaxXmlCharacters, maximum);
        limits.MaxElements = (int)(limits.MaxElements * growth);
        limits.MaxTasks = (int)(limits.MaxTasks * growth);
        limits.MaxEntities = (int)(limits.MaxEntities * growth);
        limits.MaxNativeValues = (int)(limits.MaxNativeValues * growth);
        limits.MaxTimephasedValues = (int)(limits.MaxTimephasedValues * growth);
        return limits;
    }

    internal static IEnumerable<ReaderChunk> Read(string path, ReaderOptions options, CancellationToken token) {
        using var document = ProjectDocument.Load(path, Limits(options), token);
        foreach (var chunk in Extract(document, path, options, token)) yield return chunk;
    }

    internal static IEnumerable<ReaderChunk> Read(Stream stream, string? name, ReaderOptions options, CancellationToken token) {
        var limits = Limits(options);
        limits.SourceName = name;
        using var document = ProjectDocument.Load(stream, limits, token);
        foreach (var chunk in Extract(document, name ?? "document.mpp", options, token)) yield return chunk;
    }

    private static IEnumerable<ReaderChunk> Extract(ProjectDocument document, string path, ReaderOptions options, CancellationToken token) {
        var info = document.Inspect(token);
        if (info.NativeInfo == null && info.DefaultSaveFormat != ProjectFileFormat.Mpx4)
            throw new InvalidDataException("Expected a native Microsoft Project file or MPX 4 schedule.");
        var warnings = info.ReadDiagnostics.Select(d => d.Code + ": " + d.Message).Distinct(StringComparer.Ordinal).ToArray();
        int index = 0;
        int limit = Math.Max(1, Math.Min(options.MaxTableRows, 200));
        IEnumerable<ReaderChunk> Table(string title, string[] columns, IEnumerable<string[]> source) {
            var rows = new List<IReadOnlyList<string>>(limit);
            int start = 0;
            int header = string.Join("\t", columns).Length + Environment.NewLine.Length;
            long characters = header;
            ReaderChunk Chunk() {
                var location = new ReaderLocation { Path = path, BlockIndex = index, SourceBlockIndex = start };
                var table = new ReaderTable {
                    Title = title, Kind = "project-" + title.ToLowerInvariant(), Location = location, Columns = columns,
                    Rows = rows.ToArray(), TotalRowCount = rows.Count, ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows)
                };
                var text = new StringBuilder().AppendLine(string.Join("\t", columns));
                foreach (var row in rows)
                    text.AppendLine(string.Join("\t", row.Select(cell => cell.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' '))));
                return new ReaderChunk {
                    Id = "project-" + (index++).ToString("D4", CultureInfo.InvariantCulture), Kind = ReaderInputKind.Project,
                    Location = location, Text = text.ToString(), Tables = new[] { table },
                    Warnings = index == 1 ? warnings : Array.Empty<string>()
                };
            }
            foreach (var row in source) {
                token.ThrowIfCancellationRequested();
                long length = row.Sum(cell => (long)cell.Length) + row.Length - 1 + Environment.NewLine.Length;
                if (rows.Count != 0 && (rows.Count >= limit || characters + length > options.MaxChars)) {
                    yield return Chunk();
                    start += rows.Count;
                    rows.Clear();
                    characters = header;
                }
                rows.Add(row);
                characters += length;
            }
            if (rows.Count > 0) yield return Chunk();
        }

        foreach (var chunk in Table("Project", new[] { "Name", "Format", "Tasks", "Resources", "Assignments", "ProducerVersion", "EditProfile" },
            new[] { new[] { document.Name ?? "", info.DefaultSaveFormat.ToString(), Number(info.TaskCount), Number(info.ResourceCount), Number(info.AssignmentCount),
                info.NativeInfo?.ProducerVersion ?? "", info.NativeEditSupport?.ToString() ?? "" } }))
            yield return chunk;
        foreach (var chunk in Table("Tasks", new[] { "UID", "ParentUID", "Name", "Start", "Finish", "PercentComplete", "Notes" },
            document.AllTasks.Where(t => t.Uid != 0 && t.IsNull != true).Select(t => new[] {
                Number(t.Uid), Number(t.Parent?.Uid), t.Name ?? "", Date(t.Start), Date(t.Finish), Number(t.PercentComplete), t.Notes ?? ""
            }))) yield return chunk;
        foreach (var chunk in Table("Resources", new[] { "UID", "Name", "Type" },
            document.Resources.Where(r => r.Uid != 0 && r.IsNull != true).Select(r => new[] {
                Number(r.Uid), r.Name ?? "", r.Type?.ToString() ?? ""
            }))) yield return chunk;
        foreach (var chunk in Table("Assignments", new[] { "UID", "TaskUID", "ResourceUID", "Units", "WorkMinutes", "MaterialQuantity" },
            document.Assignments.Where(a => a.Task is { Uid: not 0, IsNull: not true } && a.Resource is { Uid: not 0, IsNull: not true })
                .Select(a => new[] { Number(a.Uid), Number(a.Task!.Uid), Number(a.Resource!.Uid), Number(a.Units?.Value),
                    a.Resource.Type == ProjectResourceType.Material ? "" : Number(a.Work?.Minutes),
                    a.Resource.Type == ProjectResourceType.Material ? Number(a.Work?.Minutes / 60m) : "" })))
            yield return chunk;
    }

    private static string Number(decimal? value) => value?.ToString(CultureInfo.InvariantCulture) ?? "";
    private static string Date(DateTime? value) => value?.ToString("O", CultureInfo.InvariantCulture) ?? "";
}
