using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads print resources from the same compound report as the definition.</summary>
internal sealed class CrystalPrintResources {
    private readonly OfficeCompoundFileReader.ReadSession _compound;
    private readonly LegacyImportLimits _limits;
    private readonly CancellationToken _token;
    private readonly string _streamPrefix;
    private readonly int _availableBytes;
    private readonly Dictionary<int, (byte[] Bytes, OfficeImageInfo Info)> _images = new();
    // A picture field holds only this allowance. The compound reader and its streams
    // are not retained by a prepared report. Import finishes before any run starts.
    internal sealed class PictureAllowance(int bytes, PixelBudget pixels) {
        internal int Bytes { get; set; } = bytes;
        internal long Pixels => pixels.Remaining;
    }
    internal PictureAllowance Allowance { get; }
    private OfficeOlePropertySection? _summary;

    // A parent report passes its pixel budget to embedded children, so decoded pictures share one limit.
    internal CrystalPrintResources(OfficeCompoundFileReader.ReadSession compound, LegacyImportLimits limits,
        int decodedBytes, CancellationToken token, string streamPrefix = "", PixelBudget? pixels = null) {
        (_compound, _limits, _token) = (compound, limits, token);
        _streamPrefix = streamPrefix;
        _availableBytes = limits.MaxResourceBytes - decodedBytes;
        Pixels = pixels ?? new PixelBudget(limits.MaxImagePixels);
        Allowance = new PictureAllowance(_availableBytes, Pixels);
    }

    internal int BytesRead => _availableBytes - Allowance.Bytes;

    internal PixelBudget Pixels { get; }

    internal string ReadTitle() => ReadSummaryText(2, "The report title is missing from the summary information.");

    internal string ReadComments() => ReadSummaryText(6, "The report comments are missing from the summary information.");

    internal DateTime ReadModificationDate() {
        const string path = OfficeOlePropertySetWriter.SummaryInformationStreamName;
        if (!ReadSummary().Properties.TryGetValue(13, out var property) || property.Value is not DateTime modification) {
            throw Missing(path, "The report modification date is missing from the summary information.");
        }
        return modification.Date;
    }

    private string ReadSummaryText(uint id, string missingMessage) =>
        ReadSummary().Properties.TryGetValue(id, out var property) && property.Value is string text
            ? text : throw Missing(OfficeOlePropertySetWriter.SummaryInformationStreamName, missingMessage);

    private OfficeOlePropertySection ReadSummary() {
        if (_summary is { } existing) return existing;
        const string path = OfficeOlePropertySetWriter.SummaryInformationStreamName;
        var bytes = ReadBytes(path);
        var sections = OfficeOlePropertySetReader.ReadSections(bytes, _token);
        var summaries = sections.Where(section => section.FormatId == OfficeOlePropertySetWriter.SummaryInformationFormatId).Take(2).ToArray();
        if (summaries.Length > 1) throw Missing(path, "The report summary information is ambiguous because there are multiple matching sections.");
        if (summaries.Length == 0) throw Missing(path, "The report summary information section is missing.");
        _summary = summaries[0];
        return summaries[0];
    }

    internal (byte[] Bytes, OfficeImageInfo Info) ReadPicture(int ordinal) {
        if (_images.TryGetValue(ordinal, out var image)) return image;
        string path = "Embedding " + ordinal.ToString(CultureInfo.InvariantCulture) + "/CONTENTS";
        byte[] bytes = ReadBytes(path);
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, _token, out var info)
            || info.Format != OfficeImageFormat.Bmp || info.Width < 1 || info.Height < 1) {
            throw Missing(path, "The embedded report picture is outside the supported bitmap profile.");
        }
        // Charge the identified raster before decoding it, so neither limit is exceeded by the decoder's allocation.
        long pixels = (long)info.Width * info.Height;
        if (pixels > Pixels.Remaining) {
            throw new OfficeInspectionResourceLimitException("crystal-print-resources", nameof(_limits.MaxImagePixels), _limits.MaxImagePixels);
        }
        long rasterBytes = pixels * 4;
        if (rasterBytes > Allowance.Bytes) {
            throw new OfficeInspectionResourceLimitException("crystal-print-resources", nameof(_limits.MaxResourceBytes), _limits.MaxResourceBytes);
        }
        Pixels.Remaining -= pixels;
        Allowance.Bytes -= (int)rasterBytes;
        if (!OfficeBmpReader.TryDecode(bytes, _token, out _)) {
            throw Missing(path, "The embedded report picture is outside the supported bitmap profile.");
        }
        image = (bytes, info);
        _images.Add(ordinal, image);
        return image;
    }

    private byte[] ReadBytes(string path) {
        _token.ThrowIfCancellationRequested();
        path = _streamPrefix + path;
        var matches = _compound.Entries.Where(entry => entry.IsStream && !entry.IsFallback
            && string.Equals(entry.Path, path, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        if (matches.Length != 1) throw Missing(path, "The referenced print resource is absent or ambiguous.");
        using Stream source = _compound.OpenStream(matches[0].Path);
        if (source.Length > Allowance.Bytes) {
            throw new OfficeInspectionResourceLimitException("crystal-print-resources", nameof(_limits.MaxResourceBytes), _limits.MaxResourceBytes);
        }
        var bytes = new byte[checked((int)source.Length)];
        source.ReadExactly(bytes);
        Allowance.Bytes -= bytes.Length;
        return bytes;
    }

    /// <summary>Tracks decoded picture pixels across every report compiled from one container.</summary>
    internal sealed class PixelBudget {
        internal PixelBudget(int maximum) => Remaining = maximum;
        internal long Remaining { get; set; }
    }

    private static ReportException Missing(string path, string message) => new("CRYSTAL_PRINT_UNSUPPORTED", path, message);
}
