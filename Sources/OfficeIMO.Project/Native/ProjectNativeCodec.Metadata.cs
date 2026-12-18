using OfficeIMO.Core.Internal;
using System.Globalization;

namespace OfficeIMO.Project;

internal static partial class ProjectNativeCodec {
    private static void ReadMetadata(ProjectDocument document, OfficeCompoundFile file, CancellationToken token) {
        foreach (var name in new[] { OfficeOlePropertySetWriter.SummaryInformationStreamName, OfficeOlePropertySetWriter.DocumentSummaryInformationStreamName }) {
            if (!file.Streams.TryGetValue(name, out var bytes)) continue;
            foreach (var section in OfficeOlePropertySetReader.ReadSections(bytes, token)) {
                string? Text(uint id) => section.Properties.TryGetValue(id, out var value) ? value.AsString() : null;
                if (section.FormatId == OfficeOlePropertySetWriter.SummaryInformationFormatId) {
                    document.Properties.Title = Text(2); document.Properties.Subject = Text(3); document.Properties.Author = Text(4);
                    string? producer = Text(18);
                    document.NativeSource!.CreatedByOfficeIMO = string.Equals(producer, ProjectNativeSource.ProducerMarker, StringComparison.Ordinal);
                    string prefix = ProjectNativeSource.ProducerMarker + ":";
                    if (producer != null && producer.StartsWith(prefix, StringComparison.Ordinal)
                        && Guid.TryParseExact(producer.Substring(prefix.Length), "D", out var seed)) {
                        document.NativeSource.CreatedByOfficeIMO = true;
                        document.NativeSource.GeneratedIdentitySeed = seed;
                        document.NativeIdentity = seed;
                        if (document.Guid == seed) document.Guid = null;
                    }
                } else if (section.FormatId == OfficeOlePropertySetWriter.DocumentSummaryInformationFormatId) {
                    document.Properties.Manager = Text(14); document.Properties.Company = Text(15);
                }
            }
        }
    }
    private static void ReadCustomAliases(ProjectDocument document, OfficeCompoundFile file, ProjectNativeProfile profile, Dictionary<uint, ProjectCustomFieldDefinition> definitions, CancellationToken token) {
        foreach (var name in new[] { "Task", "Rsc", "Assn" }) {
            if (!file.Streams.TryGetValue(profile.DataRoot + "/TBknd" + name + "/Props", out var bytes)) continue;
            var properties = ProjectNativeProperties.Read(bytes, token);
            if (!properties.TryGetValue(0x04400001, out var values)) continue;
            foreach (var entry in ProjectNativeAliases.Read(values, token, out _)) {
                uint id = entry.Key;
                if (definitions.ContainsKey(id)) throw new InvalidDataException("Duplicate custom-field alias.");
                var definition = document.CustomFields.Add(); definition.FieldId = id.ToString(CultureInfo.InvariantCulture);
                definitions.Add(id, definition);
                string alias = entry.Value.Unicode().Split('\0')[0];
                definition.Alias = alias.Length == 0 ? null : alias;
            }
        }
    }
}
