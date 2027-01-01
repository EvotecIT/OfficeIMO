using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private CrystalReportProperties? _properties;

    internal void CheckStreams(OfficeCompoundFileReader.ReadSession compound, ref int decodedBytes, HashSet<string>? childScopes = null,
        bool snapshotRead = false) {
        long? promptLength = null;
        bool blankPrompt = false;
        int ordinal = 0;
        foreach (var entry in compound.Entries) {
            token.ThrowIfCancellationRequested();
            ordinal++;
            if (!entry.IsStream || entry.IsFallback || !entry.Path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            int slash = entry.Path.IndexOf('/', prefix.Length);
            if (slash >= 0) {
                if (childScopes?.Contains(entry.Path.Substring(0, slash + 1)) != true) UnknownStream(ordinal);
                continue;
            }

            string name = entry.Name;
            if (name.Equals("Contents", StringComparison.OrdinalIgnoreCase)) continue;
            // Rows are opt-in. Extra streams with a similar prefix are still unknown content.
            if (Indexed(name, "SavedRecordsStream ") || Indexed(name, "MemoValuesStream ") ||
                Indexed(name, "FormulaRecordsStream ") || snapshotRead && Indexed(name, "DataSourceManager ")) continue;
            if (name.Equals(OfficeOlePropertySetWriter.SummaryInformationStreamName, StringComparison.OrdinalIgnoreCase)) {
                var resources = new CrystalPrintResources(compound, budget.Remaining(), decodedBytes, token, prefix);
                try {
                    _properties = resources.ReadProperties();
                    budget.Characters -= (int)_properties.Characters;
                    budget.Items -= _properties.Count;
                    if (_properties.HasUnknownValues) UnknownStream(ordinal);
                } catch (Exception error) when (error is InvalidDataException or NotSupportedException or ReportException) {
                    Note("CRYSTAL_PROPERTIES_UNSUPPORTED", "Stream[" + ordinal.ToString(CultureInfo.InvariantCulture) + "]",
                        "The report summary information could not be interpreted.");
                } finally {
                    decodedBytes += resources.BytesRead;
                }
            } else if (name.Equals("QESession", StringComparison.OrdinalIgnoreCase)) {
                Note("CRYSTAL_QESESSION_UNSUPPORTED", "QESession", "The query session could not be interpreted. Its connection details have been withheld.");
            } else if (name.Equals("PromptManager", StringComparison.OrdinalIgnoreCase)) {
                if (promptLength.HasValue) throw new InvalidDataException("A report scope contains multiple prompt streams.");
                using var stream = compound.OpenStream(entry.Path);
                promptLength = stream.Length;
                // The blank directory contains two empty spans of eight bytes each.
                if (promptLength == 16 && _promptDirectory.HasValue) {
                    var bytes = new byte[16];
                    stream.ReadExactly(bytes);
                    blankPrompt = bytes.All(value => value == 0);
                }
            } else {
                UnknownStream(ordinal);
            }
        }

        if (_promptDirectory is { } directory) {
            try {
                CrystalParameterReader.ReadPromptDirectory(directory.Record, promptLength, _major == 11,
                    allowSharedText: _major == 14 && prefix.Length == 0);
            } catch (Exception error) when (error is ReportException or NotSupportedException) {
                Unknown(directory.Offset);
                blankPrompt = false;
            }
        }
        if (promptLength is > 0 && !blankPrompt)
            Note("CRYSTAL_PROMPTS_PARTIAL", "PromptManager", "Stored prompt values were not interpreted.");
    }

    private static bool Indexed(string name, string start) =>
        name.StartsWith(start, StringComparison.OrdinalIgnoreCase) && name.EndsWith("l", StringComparison.OrdinalIgnoreCase)
        && name.Length > start.Length + 1 && int.TryParse(name.Substring(start.Length, name.Length - start.Length - 1),
            NumberStyles.None, CultureInfo.InvariantCulture, out _);

    // Stream names can be supplied by an untrusted file. Identify unknown entries by directory ordinal.
    private void UnknownStream(int ordinal) =>
        Note("CRYSTAL_STREAM_UNSUPPORTED", "Stream[" + ordinal.ToString(CultureInfo.InvariantCulture) + "]",
            "An additional definition stream could not be interpreted.");
}
