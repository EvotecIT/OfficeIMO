using System.Collections.ObjectModel;

namespace OfficeIMO.Drawing;

/// <summary>
/// Decoded font program used by OfficeIMO measurement and outline rendering.
/// Implementations may be supplied by specialized packages to override the first-party engine.
/// </summary>
public interface IOfficeFontProgram {
    /// <summary>
    /// Stable provider-defined identity for the decoded program and selected instance. The value
    /// must change when rendering-relevant configuration, such as variable-font axes, changes.
    /// </summary>
    string Fingerprint { get; }

    /// <summary>Best available human-readable face name.</summary>
    string? DisplayName { get; }

    /// <summary>Selected collection face index, when the source is a font collection.</summary>
    int? CollectionIndex { get; }

    /// <summary>Font design units per em.</summary>
    int UnitsPerEm { get; }

    /// <summary>Whether the source uses CFF or CFF2 outlines.</summary>
    bool IsOpenTypeCff { get; }

    /// <summary>
    /// Whether measurement and contours already apply complete script shaping and bidirectional layout.
    /// </summary>
    bool ProvidesComplexTextLayout { get; }

    /// <summary>Returns an independent font-data snapshot suitable for an external shaping provider.</summary>
    byte[] GetFontDataForShaping();

    /// <summary>Tests whether the selected program contains glyphs for every text element.</summary>
    bool HasGlyphs(string text);

    /// <summary>Measures text at the requested font size.</summary>
    double Measure(string text, double fontSize);

    /// <summary>Measures the supplied grapheme-safe text elements.</summary>
    IReadOnlyList<double> MeasureTextElements(IReadOnlyList<string> elements, double fontSize);

    /// <summary>Returns the line height at the requested font size.</summary>
    double LineHeight(double fontSize);

    /// <summary>Returns the face line-spacing ratio.</summary>
    double LineSpacingRatio { get; }

    /// <summary>Returns filled contours for the supplied text.</summary>
    IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContours(string text, double x, double y, double fontSize);

    /// <summary>Maps one Unicode scalar to a glyph and design-unit advance.</summary>
    bool TryGetGlyphMetrics(int scalar, out int glyphId, out int advanceWidth);

    /// <summary>Measures a validated externally shaped run.</summary>
    double MeasureShapedText(string text, OfficeTextShapingResult result, double fontSize);

    /// <summary>Returns filled contours for a validated externally shaped run.</summary>
    IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContours(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize);
}

/// <summary>
/// Optional bounded outline contract for font programs that can stop contour expansion promptly.
/// Renderers use this seam for cancellation and untrusted-input output budgets while retaining
/// compatibility with existing <see cref="IOfficeFontProgram"/> implementations.
/// </summary>
public interface IOfficeBoundedFontProgram : IOfficeFontProgram {
    /// <summary>Returns contours while enforcing the maximum total point count.</summary>
    IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContoursBounded(
        string text,
        double x,
        double y,
        double fontSize,
        int maxPointCount,
        CancellationToken cancellationToken);

    /// <summary>Returns externally shaped contours while enforcing the maximum total point count.</summary>
    IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContoursBounded(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize,
        int maxPointCount,
        CancellationToken cancellationToken);
}

/// <summary>Internal seam for sharing one CFF interpreter budget across renderer-owned runs.</summary>
internal interface IOfficeCffBoundedFontProgram : IOfficeBoundedFontProgram {
    IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContoursBounded(
        string text,
        double x,
        double y,
        double fontSize,
        int maxPointCount,
        CancellationToken cancellationToken,
        OfficeCffOperationBudget operationBudget);

    IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContoursBounded(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize,
        int maxPointCount,
        CancellationToken cancellationToken,
        OfficeCffOperationBudget operationBudget);
}

/// <summary>
/// Optional vertical-metrics contract for aligning fallback runs from different font faces on one baseline.
/// </summary>
public interface IOfficeFontBaselineMetrics {
    /// <summary>Returns the distance from the top of the face line box to its baseline.</summary>
    double BaselineOffset(double fontSize);
}

/// <summary>
/// Internal seam used to keep an external shaping engine on the same selected
/// variable-font instance as the first-party metrics and outline engine.
/// </summary>
internal interface IOfficeVariableFontProgram {
    IReadOnlyDictionary<string, float> VariationCoordinatesForShaping { get; }
}

/// <summary>Request passed to an optional font-program provider.</summary>
public sealed class OfficeFontProgramLoadRequest {
    private readonly byte[] _data;
    private readonly IReadOnlyDictionary<string, float> _variationCoordinates;

    internal OfficeFontProgramLoadRequest(
        string familyName,
        byte[] data,
        OfficeFontStyle style,
        OfficeFontContainerFormat containerFormat,
        int maximumDecodedBytes,
        IReadOnlyDictionary<string, float>? variationCoordinates = null) {
        FamilyName = familyName;
        _data = (byte[])data.Clone();
        Style = style;
        ContainerFormat = containerFormat;
        MaxDecodedBytes = maximumDecodedBytes;
        var variationSnapshot = new Dictionary<string, float>(StringComparer.Ordinal);
        if (variationCoordinates != null) {
            foreach (KeyValuePair<string, float> coordinate in variationCoordinates) {
                variationSnapshot[coordinate.Key] = coordinate.Value;
            }
        }
        _variationCoordinates = new ReadOnlyDictionary<string, float>(variationSnapshot);
    }

    /// <summary>CSS/Office family requested by the caller.</summary>
    public string FamilyName { get; }

    /// <summary>Requested face style.</summary>
    public OfficeFontStyle Style { get; }

    /// <summary>Detected source container.</summary>
    public OfficeFontContainerFormat ContainerFormat { get; }

    /// <summary>Maximum decoded bytes the provider may retain for this face.</summary>
    public int MaxDecodedBytes { get; }

    /// <summary>
    /// Resolved design-space coordinates for the selected variable-font instance. The collection
    /// is an immutable request snapshot and is empty when no axes were selected.
    /// </summary>
    public IReadOnlyDictionary<string, float> VariationCoordinates => _variationCoordinates;

    /// <summary>Returns an independent copy of the bounded source bytes.</summary>
    public byte[] Bytes => (byte[])_data.Clone();

    internal byte[] DataSnapshot => _data;
}

/// <summary>Successful result returned by an optional font-program provider.</summary>
public sealed class OfficeFontProgramLoadResult {
    private readonly byte[]? _staticOpenTypeData;

    /// <summary>Creates a successful provider result.</summary>
    /// <param name="program">Decoded measurement and outline program.</param>
    /// <param name="decodedByteCount">Total decoded bytes retained by the program.</param>
    /// <param name="staticOpenTypeData">
    /// Optional independent sfnt snapshot that is safe to embed as a non-variable PDF font.
    /// Leave null when the provider cannot supply a normalized static sfnt snapshot, or for active
    /// variable-font instances that must be outlined.
    /// </param>
    public OfficeFontProgramLoadResult(
        IOfficeFontProgram program,
        int decodedByteCount,
        byte[]? staticOpenTypeData = null) {
        Program = program ?? throw new ArgumentNullException(nameof(program));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(decodedByteCount);
        DecodedByteCount = decodedByteCount;
        _staticOpenTypeData = staticOpenTypeData == null ? null : (byte[])staticOpenTypeData.Clone();
    }

    /// <summary>Decoded measurement and outline program.</summary>
    public IOfficeFontProgram Program { get; }

    /// <summary>Total decoded bytes retained by the program.</summary>
    public int DecodedByteCount { get; }

    /// <summary>Whether the provider supplied a static sfnt program safe for PDF embedding.</summary>
    public bool CanEmbedAsStaticPdfFont => _staticOpenTypeData != null;

    /// <summary>Returns an independent static sfnt snapshot when PDF embedding is safe.</summary>
    public byte[]? StaticOpenTypeData =>
        _staticOpenTypeData == null ? null : (byte[])_staticOpenTypeData.Clone();

    internal byte[]? StaticOpenTypeDataSnapshot => _staticOpenTypeData;
}

/// <summary>
/// Optional decoder and outline-engine override seam for specialized font engines.
/// </summary>
public interface IOfficeFontProgramProvider {
    /// <summary>
    /// Attempts to load a bounded font program. Return <see langword="false"/> when the provider does
    /// not support the supplied container or face.
    /// </summary>
    bool TryLoad(OfficeFontProgramLoadRequest request,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeFontProgramLoadResult? result);
}
