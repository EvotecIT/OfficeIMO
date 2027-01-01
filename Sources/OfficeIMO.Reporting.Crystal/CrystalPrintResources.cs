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
    internal sealed class Cache {
        internal readonly Dictionary<int, (byte[] Bytes, OfficeImageInfo Info)> Images = new();
        internal CrystalReportProperties? Summary;
    }
    private readonly Cache _cache;
    // A picture field holds only this allowance. The compound reader and its streams
    // are not retained by a prepared report. Import finishes before any run starts.
    internal sealed class PictureAllowance(int bytes, PixelBudget pixels) {
        internal int Bytes { get; set; } = bytes;
        internal long Pixels => pixels.Remaining;
    }
    internal PictureAllowance Allowance { get; }
    private Dictionary<string, string?>? _paths;

    // A parent report passes its pixel budget to embedded children, so decoded pictures share one limit.
    internal CrystalPrintResources(OfficeCompoundFileReader.ReadSession compound, LegacyImportLimits limits,
        int decodedBytes, CancellationToken token, string streamPrefix = "", PixelBudget? pixels = null,
        CrystalReportProperties? properties = null, Cache? cache = null) {
        (_compound, _limits, _token) = (compound, limits, token);
        _streamPrefix = streamPrefix;
        _cache = cache ?? new Cache();
        _cache.Summary ??= properties;
        _availableBytes = limits.ResourceByteBudget() - decodedBytes;
        Pixels = pixels ?? new PixelBudget(limits.MaxImagePixels);
        Allowance = new PictureAllowance(_availableBytes, Pixels);
    }

    internal int BytesRead => _availableBytes - Allowance.Bytes;

    internal PixelBudget Pixels { get; }

    internal string ReadTitle() => ReadProperties().Title ?? throw MissingProperty("title");

    internal string ReadComments() => ReadProperties().Comments ?? throw MissingProperty("comments");

    internal DateTime ReadModificationDate() => ReadProperties().Modified?.Date ?? throw MissingProperty("modification date");

    internal CrystalReportProperties ReadProperties() {
        if (_cache.Summary is { } existing) return existing;
        var bytes = ReadBytes(OfficeOlePropertySetWriter.SummaryInformationStreamName);
        var properties = new CrystalReportProperties(OfficeOlePropertySetReader.ReadSections(bytes, _token));
        if (properties.Characters > _limits.MaxTextCharacters)
            throw OfficeInspectionLimit.Exceeded("crystal-print-resources", nameof(_limits.MaxTextCharacters), _limits.MaxTextCharacters);
        if (properties.Count > _limits.MaxItems)
            throw OfficeInspectionLimit.Exceeded("crystal-print-resources", nameof(_limits.MaxItems), _limits.MaxItems);
        return _cache.Summary = properties;
    }

    internal static ReportException MissingProperty(string name) =>
        Missing(OfficeOlePropertySetWriter.SummaryInformationStreamName, $"The report {name} {(name == "comments" ? "are" : "is")} missing from the summary information.");

    internal static string PicturePath(int ordinal) =>
        "Embedding " + ordinal.ToString(CultureInfo.InvariantCulture) + "/CONTENTS";

    internal (byte[] Bytes, OfficeImageInfo Info) ReadPicture(int ordinal) {
        if (_cache.Images.TryGetValue(ordinal, out var image)) return image;
        string path = PicturePath(ordinal);
        byte[] bytes = ReadBytes(path);
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, _token, out var info)
            || info.Format != OfficeImageFormat.Bmp || info.Width < 1 || info.Height < 1) {
            throw Missing(path, "The embedded report picture is outside the supported bitmap profile.");
        }
        // Charge the identified raster before decoding it, so neither limit is exceeded by the decoder's allocation.
        long pixels = (long)info.Width * info.Height;
        if (pixels > Pixels.Remaining) {
            throw OfficeInspectionLimit.Exceeded("crystal-print-resources", nameof(_limits.MaxImagePixels), _limits.MaxImagePixels);
        }
        long rasterBytes = pixels * 4;
        if (rasterBytes > Allowance.Bytes) {
            throw OfficeInspectionLimit.Exceeded("crystal-print-resources", nameof(_limits.MaxResourceBytes), _limits.MaxResourceBytes);
        }
        Pixels.Remaining -= pixels;
        Allowance.Bytes -= (int)rasterBytes;
        if (!OfficeBmpReader.TryDecode(bytes, _token, out _)) {
            throw Missing(path, "The embedded report picture is outside the supported bitmap profile.");
        }
        image = (bytes, info);
        _cache.Images.Add(ordinal, image);
        return image;
    }

    private byte[] ReadBytes(string path) {
        _token.ThrowIfCancellationRequested();
        path = _streamPrefix + path;
        if (_paths is null) {
            _paths = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in _compound.Entries) {
                _token.ThrowIfCancellationRequested();
                if (entry.IsStream && !entry.IsFallback && entry.Path.StartsWith(_streamPrefix, StringComparison.OrdinalIgnoreCase))
                    _paths[entry.Path] = _paths.ContainsKey(entry.Path) ? null : entry.Path;
            }
        }
        if (!_paths.TryGetValue(path, out string? exact) || exact is null)
            throw Missing(path, "The referenced print resource is absent or ambiguous.");
        using Stream source = _compound.OpenStream(exact);
        if (source.Length > Allowance.Bytes) {
            throw OfficeInspectionLimit.Exceeded("crystal-print-resources", nameof(_limits.MaxResourceBytes), _limits.MaxResourceBytes);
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
