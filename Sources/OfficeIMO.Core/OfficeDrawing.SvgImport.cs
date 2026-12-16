namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Number of SVG elements or declarations that were omitted or drawn with a fallback when
    /// <see cref="OfficeSvgDrawingReader"/> produced this drawing; zero for drawings built in code.
    /// </summary>
    public int UnsupportedSvgFeatureCount { get; internal set; }
}
