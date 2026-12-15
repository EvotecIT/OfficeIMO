namespace OfficeIMO;

/// <summary>
/// Standard physical page sizes, by property or by name.
/// </summary>
/// <remarks>ISO sizes use their exact millimetre dimensions; US and other inch-based sizes use exact inches.</remarks>
public static class OfficePageSizes {
    private static readonly IReadOnlyDictionary<string, OfficePageSize> KnownSizes = new Dictionary<string, OfficePageSize>(StringComparer.OrdinalIgnoreCase) {
        ["A0"] = Millimeters(841D, 1189D),
        ["A1"] = Millimeters(594D, 841D),
        ["A2"] = Millimeters(420D, 594D),
        ["A3"] = Millimeters(297D, 420D),
        ["A4"] = Millimeters(210D, 297D),
        ["A5"] = Millimeters(148D, 210D),
        ["A6"] = Millimeters(105D, 148D),
        ["A7"] = Millimeters(74D, 105D),
        ["A8"] = Millimeters(52D, 74D),
        ["A9"] = Millimeters(37D, 52D),
        ["A10"] = Millimeters(26D, 37D),
        ["B0"] = Millimeters(1000D, 1414D),
        ["B1"] = Millimeters(707D, 1000D),
        ["B2"] = Millimeters(500D, 707D),
        ["B3"] = Millimeters(353D, 500D),
        ["B4"] = Millimeters(250D, 353D),
        ["B5"] = Millimeters(176D, 250D),
        ["B6"] = Millimeters(125D, 176D),
        ["B7"] = Millimeters(88D, 125D),
        ["B8"] = Millimeters(62D, 88D),
        ["B9"] = Millimeters(44D, 62D),
        ["B10"] = Millimeters(31D, 44D),
        ["B4Jis"] = Millimeters(257D, 364D),
        ["B5Jis"] = Millimeters(182D, 257D),
        ["B6Jis"] = Millimeters(128D, 182D),
        ["EnvelopeDl"] = Millimeters(110D, 220D),
        ["EnvelopeC5"] = Millimeters(162D, 229D),
        ["EnvelopeC4"] = Millimeters(229D, 324D),
        ["EnvelopeB5"] = Millimeters(176D, 250D),
        ["JapanesePostcard"] = Millimeters(100D, 148D),
        ["Letter"] = Inches(8.5D, 11D),
        ["Legal"] = Inches(8.5D, 14D),
        ["Tabloid"] = Inches(11D, 17D),
        ["Ledger"] = Inches(17D, 11D),
        ["Statement"] = Inches(5.5D, 8.5D),
        ["Executive"] = Inches(7.25D, 10.5D),
        ["CSheet"] = Inches(17D, 22D),
        ["Envelope9"] = Inches(3.875D, 8.875D),
        ["Envelope10"] = Inches(4.125D, 9.5D),
        ["EnvelopeMonarch"] = Inches(3.875D, 7.5D),
        ["IndexCard"] = Inches(3D, 5D),
        ["Billfold"] = Inches(3.75D, 6.75D)
    };

    /// <summary>ISO A0, 841 x 1189 millimeters.</summary>
    public static OfficePageSize A0 => KnownSizes["A0"];

    /// <summary>ISO A1, 594 x 841 millimeters.</summary>
    public static OfficePageSize A1 => KnownSizes["A1"];

    /// <summary>ISO A2, 420 x 594 millimeters.</summary>
    public static OfficePageSize A2 => KnownSizes["A2"];

    /// <summary>ISO A3, 297 x 420 millimeters.</summary>
    public static OfficePageSize A3 => KnownSizes["A3"];

    /// <summary>ISO A4, 210 x 297 millimeters.</summary>
    public static OfficePageSize A4 => KnownSizes["A4"];

    /// <summary>ISO A5, 148 x 210 millimeters.</summary>
    public static OfficePageSize A5 => KnownSizes["A5"];

    /// <summary>ISO A6, 105 x 148 millimeters.</summary>
    public static OfficePageSize A6 => KnownSizes["A6"];

    /// <summary>ISO A7, 74 x 105 millimeters.</summary>
    public static OfficePageSize A7 => KnownSizes["A7"];

    /// <summary>ISO A8, 52 x 74 millimeters.</summary>
    public static OfficePageSize A8 => KnownSizes["A8"];

    /// <summary>ISO A9, 37 x 52 millimeters.</summary>
    public static OfficePageSize A9 => KnownSizes["A9"];

    /// <summary>ISO A10, 26 x 37 millimeters.</summary>
    public static OfficePageSize A10 => KnownSizes["A10"];

    /// <summary>ISO B0, 1000 x 1414 millimeters.</summary>
    public static OfficePageSize B0 => KnownSizes["B0"];

    /// <summary>ISO B1, 707 x 1000 millimeters.</summary>
    public static OfficePageSize B1 => KnownSizes["B1"];

    /// <summary>ISO B2, 500 x 707 millimeters.</summary>
    public static OfficePageSize B2 => KnownSizes["B2"];

    /// <summary>ISO B3, 353 x 500 millimeters.</summary>
    public static OfficePageSize B3 => KnownSizes["B3"];

    /// <summary>ISO B4, 250 x 353 millimeters.</summary>
    public static OfficePageSize B4 => KnownSizes["B4"];

    /// <summary>ISO B5, 176 x 250 millimeters.</summary>
    public static OfficePageSize B5 => KnownSizes["B5"];

    /// <summary>ISO B6, 125 x 176 millimeters.</summary>
    public static OfficePageSize B6 => KnownSizes["B6"];

    /// <summary>ISO B7, 88 x 125 millimeters.</summary>
    public static OfficePageSize B7 => KnownSizes["B7"];

    /// <summary>ISO B8, 62 x 88 millimeters.</summary>
    public static OfficePageSize B8 => KnownSizes["B8"];

    /// <summary>ISO B9, 44 x 62 millimeters.</summary>
    public static OfficePageSize B9 => KnownSizes["B9"];

    /// <summary>ISO B10, 31 x 44 millimeters.</summary>
    public static OfficePageSize B10 => KnownSizes["B10"];

    /// <summary>JIS B4, 257 x 364 millimeters.</summary>
    public static OfficePageSize B4Jis => KnownSizes["B4Jis"];

    /// <summary>JIS B5, 182 x 257 millimeters.</summary>
    public static OfficePageSize B5Jis => KnownSizes["B5Jis"];

    /// <summary>JIS B6, 128 x 182 millimeters.</summary>
    public static OfficePageSize B6Jis => KnownSizes["B6Jis"];

    /// <summary>DL envelope, 110 x 220 millimeters.</summary>
    public static OfficePageSize EnvelopeDl => KnownSizes["EnvelopeDl"];

    /// <summary>C5 envelope, 162 x 229 millimeters.</summary>
    public static OfficePageSize EnvelopeC5 => KnownSizes["EnvelopeC5"];

    /// <summary>C4 envelope, 229 x 324 millimeters.</summary>
    public static OfficePageSize EnvelopeC4 => KnownSizes["EnvelopeC4"];

    /// <summary>B5 envelope, 176 x 250 millimeters.</summary>
    public static OfficePageSize EnvelopeB5 => KnownSizes["EnvelopeB5"];

    /// <summary>Japanese postcard, 100 x 148 millimeters.</summary>
    public static OfficePageSize JapanesePostcard => KnownSizes["JapanesePostcard"];

    /// <summary>US Letter, 8.5 x 11 inches.</summary>
    public static OfficePageSize Letter => KnownSizes["Letter"];

    /// <summary>US Legal, 8.5 x 14 inches.</summary>
    public static OfficePageSize Legal => KnownSizes["Legal"];

    /// <summary>US Tabloid, 11 x 17 inches.</summary>
    public static OfficePageSize Tabloid => KnownSizes["Tabloid"];

    /// <summary>US Ledger, landscape, 17 x 11 inches.</summary>
    public static OfficePageSize Ledger => KnownSizes["Ledger"];

    /// <summary>US Statement, 5.5 x 8.5 inches.</summary>
    public static OfficePageSize Statement => KnownSizes["Statement"];

    /// <summary>US Executive, 7.25 x 10.5 inches.</summary>
    public static OfficePageSize Executive => KnownSizes["Executive"];

    /// <summary>US C sheet, 17 x 22 inches.</summary>
    public static OfficePageSize CSheet => KnownSizes["CSheet"];

    /// <summary>Number 9 envelope, 3.875 x 8.875 inches.</summary>
    public static OfficePageSize Envelope9 => KnownSizes["Envelope9"];

    /// <summary>Number 10 envelope, 4.125 x 9.5 inches.</summary>
    public static OfficePageSize Envelope10 => KnownSizes["Envelope10"];

    /// <summary>Monarch envelope, 3.875 x 7.5 inches.</summary>
    public static OfficePageSize EnvelopeMonarch => KnownSizes["EnvelopeMonarch"];

    /// <summary>Index card, 3 x 5 inches.</summary>
    public static OfficePageSize IndexCard => KnownSizes["IndexCard"];

    /// <summary>Billfold page, 3.75 x 6.75 inches.</summary>
    public static OfficePageSize Billfold => KnownSizes["Billfold"];

    /// <summary>Names accepted by <see cref="Get"/> and <see cref="TryGet"/>, which match the property names.</summary>
    public static IReadOnlyCollection<string> Names { get; } = Array.AsReadOnly(KnownSizes.Keys.ToArray());

    /// <summary>Resolves a page-size name such as <c>A4</c> or <c>letter</c>, ignoring case and surrounding white space.</summary>
    /// <param name="name">Page-size name.</param>
    /// <param name="pageSize">The size when the name is known.</param>
    /// <returns><c>true</c> when the name is known.</returns>
    public static bool TryGet(string? name, out OfficePageSize pageSize) {
        pageSize = default;
        return !string.IsNullOrWhiteSpace(name) && KnownSizes.TryGetValue(name!.Trim(), out pageSize);
    }

    /// <summary>Resolves a page-size name such as <c>A4</c> or <c>letter</c>, ignoring case and surrounding white space.</summary>
    /// <param name="name">Page-size name.</param>
    /// <returns>The named size.</returns>
    /// <exception cref="ArgumentException">The name is not a known page size.</exception>
    public static OfficePageSize Get(string name) =>
        TryGet(name, out OfficePageSize pageSize) ? pageSize : throw new ArgumentException("Unknown page size name '" + name + "'.", nameof(name));

    private static OfficePageSize Millimeters(double width, double height) =>
        new OfficePageSize(OfficeLength.Millimeters(width), OfficeLength.Millimeters(height));

    private static OfficePageSize Inches(double width, double height) =>
        new OfficePageSize(OfficeLength.Inches(width), OfficeLength.Inches(height));
}
