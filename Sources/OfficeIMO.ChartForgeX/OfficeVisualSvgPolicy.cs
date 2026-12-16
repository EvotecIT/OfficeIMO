namespace OfficeIMO.ChartForgeX;

/// <summary>Chooses how a ChartForgeX visual is drawn when its SVG uses features OfficeIMO.Drawing cannot preserve.</summary>
/// <remarks>
/// To refuse a visual that cannot be kept as complete vector content, set <see cref="OfficeOutputOptions.LossPolicy"/> to
/// <see cref="OfficeLossPolicy.Fail"/>: the conversion then throws <see cref="OfficeConversionException"/> instead of using
/// a PNG or leaving features out.
/// </remarks>
public enum OfficeVisualSvgPolicy {
    /// <summary>Keep the imported vector scene and report any unsupported SVG features.</summary>
    PreserveVector,
    /// <summary>Rasterize the artifact when the SVG importer reports unsupported features.</summary>
    RasterizeWhenNeeded
}
