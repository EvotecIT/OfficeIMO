using System.Collections.ObjectModel;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal sealed partial class MsiPackageReader {
    internal MsiPackageMetadata ReadMetadata(bool includeSummary, bool includeCustomActions) {
        var properties = new Dictionary<string, string>(StringComparer.Ordinal);
        if (_schemas.ContainsKey("Property")) {
            foreach (object?[] row in Table("Property", "Property", "Value")) {
                _token.ThrowIfCancellationRequested();
                string key = RequiredIdentifier(row[0], "Property.Property");
                if (properties.ContainsKey(key)) throw new ArchiveCorruptionException("MSI Property table repeats an identifier.");
                properties.Add(key, RequiredString(row[1], "Property.Value"));
            }
        }

        MsiPackageSummary? summary = includeSummary && ReadSummary() is { } section
            ? new MsiPackageSummary(SummaryValue(section, 4) as string, SummaryValue(section, 6) as string,
                SummaryValue(section, 9) as string, SummaryValue(section, 7) as string,
                SummaryValue(section, 12) as DateTime?, SummaryValue(section, 13) as DateTime?)
            : null;
        IReadOnlyList<MsiCustomActionEntry> actions = includeCustomActions ? ReadCustomActions() : Array.Empty<MsiCustomActionEntry>();
        _token.ThrowIfCancellationRequested();
        return new MsiPackageMetadata(new ReadOnlyDictionary<string, string>(properties), summary, actions);
    }

    private static object? SummaryValue(OfficeOlePropertySection section, uint property) =>
        section.Properties.TryGetValue(property, out OfficeOlePropertyValue? value) ? value.Value : null;

    private IReadOnlyList<MsiCustomActionEntry> ReadCustomActions() {
        if (!_schemas.TryGetValue("CustomAction", out MsiColumn[]? schema)) return Array.Empty<MsiCustomActionEntry>();
        bool extended = schema.Any(column => column.Name == "ExtendedType");
        object?[][] rows = extended ? Table("CustomAction", "Action", "Type", "Source", "Target", "ExtendedType")
            : Table("CustomAction", "Action", "Type", "Source", "Target");
        var actions = new MsiCustomActionEntry[rows.Length];
        var identifiers = new HashSet<string>(StringComparer.Ordinal);
        for (int index = 0; index < rows.Length; index++) {
            _token.ThrowIfCancellationRequested();
            object?[] row = rows[index];
            string action = RequiredIdentifier(row[0], "CustomAction.Action");
            if (!identifiers.Add(action)) throw new ArchiveCorruptionException("MSI CustomAction table repeats an identifier.");
            actions[index] = new MsiCustomActionEntry(action, RequiredInteger(row[1], "CustomAction.Type"),
                row[2] as string, row[3] as string, extended ? row[4] as int? : null);
        }
        return Array.AsReadOnly(actions);
    }
}
