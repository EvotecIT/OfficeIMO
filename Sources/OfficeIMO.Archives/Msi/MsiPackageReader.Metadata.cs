using System.Collections.ObjectModel;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal sealed partial class MsiPackageReader {
    internal MsiPackageInfo ReadPackageInfo(bool includeSummary, bool includeCustomActions) {
        var properties = new Dictionary<string, string>(StringComparer.Ordinal);
        if (_schemas.ContainsKey("Property")) {
            foreach (object?[] row in Table("Property", "Property", "Value")) {
                _token.ThrowIfCancellationRequested();
                string key = RequiredIdentifier(row[0], "Property.Property");
                if (properties.ContainsKey(key)) throw ArchiveCorruption.Create("MSI Property table repeats an identifier.");
                properties.Add(key, RequiredString(row[1], "Property.Value"));
            }
        }

        MsiPackageSummary? summary = includeSummary && ReadSummary() is { } section
            ? new MsiPackageSummary(SummaryValue(section, 4) as string, SummaryValue(section, 6) as string,
                SummaryValue(section, 9) as string, SummaryValue(section, 7) as string,
                SummaryTime(section, 12), SummaryTime(section, 13))
            : null;
        IReadOnlyList<MsiCustomActionEntry> actions = includeCustomActions ? ReadCustomActions() : Array.Empty<MsiCustomActionEntry>();
        _token.ThrowIfCancellationRequested();
        return new MsiPackageInfo(new ReadOnlyDictionary<string, string>(properties), summary, actions);
    }

    private static DateTimeOffset? SummaryTime(OfficeOlePropertySection section, uint property) =>
        SummaryValue(section, property) is DateTime time ? new DateTimeOffset(DateTime.SpecifyKind(time, DateTimeKind.Utc)) : null;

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
            if (!identifiers.Add(action)) throw ArchiveCorruption.Create("MSI CustomAction table repeats an identifier.");
            actions[index] = new MsiCustomActionEntry(action, RequiredInteger(row[1], "CustomAction.Type"),
                row[2] as string, row[3] as string, extended ? row[4] as int? : null);
        }
        return Array.AsReadOnly(actions);
    }
}
