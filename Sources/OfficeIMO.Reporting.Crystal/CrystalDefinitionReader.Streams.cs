using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private CrystalReportProperties? _properties;
    private readonly Dictionary<string, List<PictureReference>> _pictures = new(StringComparer.OrdinalIgnoreCase);

    private readonly record struct PictureReference(CrystalReportObject Item, int Ordinal, int X, int Y, int Offset);

    private void AddPicture(CrystalReportObject item, int ordinal, (int X, int Y) scale, int offset) {
        string path = prefix + CrystalPrintResources.PicturePath(ordinal);
        if (!_pictures.TryGetValue(path, out var references)) _pictures.Add(path, references = []);
        references.Add(new PictureReference(item, ordinal, scale.X, scale.Y, offset));
    }

    private void ReadPictures(OfficeCompoundFileReader.ReadSession compound, ref int decodedBytes) {
        if (_pictures.Count == 0) return;
        var resources = new CrystalPrintResources(compound, budget.Remaining(), decodedBytes, token, prefix, budget.Pixels,
            cache: budget.Resources(prefix));
        foreach (var references in _pictures.Values) {
            token.ThrowIfCancellationRequested();
            try {
                var (bytes, info) = resources.ReadPicture(references[0].Ordinal);
                string hash = CrystalReport.GetSha256(bytes);
                foreach (var reference in references) {
                    token.ThrowIfCancellationRequested();
                    reference.Item.EmbeddedPicture = (info.Format.ToString(), info.Width, info.Height,
                        reference.X / 1000d, reference.Y / 1000d, hash);
                }
            } catch (Exception error) when (error is InvalidDataException or NotSupportedException or ReportException) {
                foreach (var reference in references) {
                    token.ThrowIfCancellationRequested();
                    Note("CRYSTAL_PICTURE_UNSUPPORTED", At(reference.Offset),
                        "The referenced picture is missing, ambiguous or outside the supported image formats.");
                }
            }
        }
        decodedBytes += resources.BytesRead;
    }

    internal void CheckStreams(OfficeCompoundFileReader.ReadSession compound, ref int decodedBytes, HashSet<string>? childScopes = null) {
        var streams = ExpectedSavedStreams();
        if (streams is not null) {
            // Validate allocation metadata once for the whole compound document.
            // Two entries with matching lengths must not share the same sectors.
            if (budget.SavedAllocationValid is null) {
                try {
                    compound.ValidateAllocation();
                    budget.SavedAllocationValid = true;
                } catch (InvalidDataException) {
                    budget.SavedAllocationValid = false;
                }
            }
            if (budget.SavedAllocationValid == false)
                SavedStreamProblem("CRYSTAL_SAVED_STREAM_ALLOCATION", "DataSourceManager",
                    "The saved streams could not be verified as separate allocations.");
        }
        long? promptLength = null;
        bool blankPrompt = false;
        int ordinal = 0;
        foreach (var entry in compound.Entries) {
            token.ThrowIfCancellationRequested();
            ordinal++;
            if (!entry.IsStream || entry.IsFallback || !entry.Path.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            int slash = entry.Path.IndexOf('/', prefix.Length);
            if (slash >= 0) {
                if (!_pictures.ContainsKey(entry.Path) && childScopes?.Contains(entry.Path.Substring(0, slash + 1)) != true)
                    UnknownStream(ordinal);
                continue;
            }

            string name = entry.Name;
            if (name.Equals("Contents", StringComparison.OrdinalIgnoreCase)) continue;
            if (Directory.Present && Indexed(name, "DataSourceManager ")) continue;
            // Do not open the payload. Only the exact entries referenced by a decoded
            // directory belong to it. An extra stream with a similar name is unknown.
            if (streams is not null && streams.TryGetValue(name, out long length)) {
                if (entry.Size != length) SavedStreamProblem("CRYSTAL_SAVED_STREAM_LENGTH", name,
                    "The stored stream length disagrees with the saved directory.");
                streams.Remove(name);
                continue;
            }
            if (name.Equals(OfficeOlePropertySetWriter.SummaryInformationStreamName, StringComparison.OrdinalIgnoreCase)) {
                var resources = new CrystalPrintResources(compound, budget.Remaining(), decodedBytes, token, prefix,
                    cache: budget.Resources(prefix));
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
                using (var session = compound.OpenStream(entry.Path))
                using (var hash = System.Security.Cryptography.SHA256.Create())
                    _querySession = BitConverter.ToString(hash.ComputeHash(session));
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

        if (streams is not null) {
            foreach (string missing in streams.Keys)
                SavedStreamProblem("CRYSTAL_SAVED_STREAM_MISSING", missing, "A stream listed in the saved directory is missing.");
        }
        budget.SavedDirectories?.Add(prefix, Directory);
        ReadPictures(compound, ref decodedBytes);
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

    internal static bool Indexed(string name, string start) =>
        name.StartsWith(start, StringComparison.OrdinalIgnoreCase) && name.EndsWith("l", StringComparison.OrdinalIgnoreCase)
        && name.Length > start.Length + 1 && (name[start.Length] != '0' || name.Length == start.Length + 2)
        && int.TryParse(name.Substring(start.Length, name.Length - start.Length - 1),
            NumberStyles.None, CultureInfo.InvariantCulture, out _);

    // Stream names can be supplied by an untrusted file. Identify unknown entries by directory ordinal.
    private void UnknownStream(int ordinal) =>
        Note("CRYSTAL_STREAM_UNSUPPORTED", "Stream[" + ordinal.ToString(CultureInfo.InvariantCulture) + "]",
            "An additional definition stream could not be interpreted.");
}
