namespace OfficeIMO.Drawing;

/// <summary>Font-unit line metrics used by document layout, independently of PDF descriptor rounding.</summary>
internal readonly struct OfficeOpenTypeLineMetrics {
    private OfficeOpenTypeLineMetrics(double horizontalAdvance, double ascent, double descent, OfficeOpenTypeDeviceMetrics? deviceMetrics,
        double hheaAscent, double hheaDescent, double hheaLineGap, bool isFixedPitch, double eastAsianLeading, bool usesWindowsLine) {
        IsFixedPitch = isFixedPitch;
        _usesWindowsLine = usesWindowsLine;
        // That leading replaces the external leading the font asks for, which SimSun, PMingLiU and Yu Gothic all have.
        EastAsianLeadingRatio = eastAsianLeading;
        HorizontalAdvanceRatio = eastAsianLeading > 0D ? ascent + descent + EastAsianLeadingRatio : horizontalAdvance;
        _ownAdvanceRatio = horizontalAdvance;
        AscentRatio = ascent;
        DescentRatio = descent;
        _deviceMetrics = deviceMetrics;
        HheaAscentRatio = hheaAscent;
        HheaDescentRatio = hheaDescent;
        HheaLineGapRatio = hheaLineGap;
    }

    private readonly OfficeOpenTypeDeviceMetrics? _deviceMetrics;
    private readonly double _ownAdvanceRatio;
    private readonly bool _usesWindowsLine;

    // Word gives a font made for Chinese, Japanese or Korean text three tenths more than its ascent and descent,
    // half of it above the glyphs and half below, each in whole font units. The font decides, so Latin text set in it gets the same line.
    private const double EastAsianLeading = 0.3D;

    private double EastAsianLeadingRatio { get; init; }

    /// <summary>The height of a single line in Word, per point of font size.</summary>
    internal double HorizontalAdvanceRatio { get; private init; }

    /// <summary>The part of that single line below the baseline.</summary>
    internal double LineBoxDescentRatio => DescentRatio + EastAsianLeadingRatio / 2D;

    /// <summary>
    /// The metrics of a font that only stands in for characters the document's font lacks: it can cover
    /// East Asian text without being the East Asian font Word would have measured.
    /// </summary>
    internal OfficeOpenTypeLineMetrics WithoutEastAsianLeading() => EastAsianLeadingRatio == 0D ? this
        : this with { EastAsianLeadingRatio = 0D, HorizontalAdvanceRatio = _ownAdvanceRatio };

    /// <summary>
    /// The line Word for Mac gives the font. macOS reads a font's height from its horizontal header, where Windows
    /// reads the OS/2 Windows metrics, and fonts such as Roboto and Book Antiqua state different heights there. A
    /// header of one em or less, such as Helvetica's, leaves no room between lines, so it is not used. A header that
    /// states the same height as the Windows metrics, such as Calibri's, leaves the baseline where those put it.
    /// </summary>
    internal OfficeOpenTypeLineMetrics WithHorizontalHeaderLine() =>
        !_usesWindowsLine || EastAsianLeadingRatio != 0D || HheaAscentRatio + HheaDescentRatio + HheaLineGapRatio is var line && (line <= 1D || Math.Abs(line - AscentRatio - DescentRatio) < 1E-9D) ? this
        : this with { AscentRatio = HheaAscentRatio, DescentRatio = HheaDescentRatio, HorizontalAdvanceRatio = HheaAscentRatio + HheaDescentRatio + HheaLineGapRatio };

    internal double AscentRatio { get; private init; }
    internal double DescentRatio { get; private init; }

    // CSS uses the horizontal header independently of Word's OS/2/VDMX policy.
    internal double HheaAscentRatio { get; }
    internal double HheaDescentRatio { get; }
    internal double HheaLineGapRatio { get; }

    // The post table's isFixedPitch flag: every glyph shares one advance width.
    internal bool IsFixedPitch { get; }

    // Device metrics affect alignment inside a line, independently of its advance.
    internal void GetDeviceMetrics(double fontSize, double pointsPerPixel, out double ascent, out double descent) {
        double pixels = Math.Max(1D, Math.Round(fontSize / pointsPerPixel, MidpointRounding.AwayFromZero));
        if (pixels <= ushort.MaxValue && _deviceMetrics?.TryGetHeight((int)pixels, out ascent, out descent) == true) return;
        ascent = Math.Round(pixels * AscentRatio, MidpointRounding.AwayFromZero);
        descent = Math.Round(pixels * DescentRatio, MidpointRounding.AwayFromZero);
    }

    /// <summary>
    /// The farthest Word raises or lowers script text of this font: a superscript reaches the top of the text's line and a
    /// subscript its bottom, where only the subscript keeps the smaller size's own line gap. Word measures the two sizes in whole half points.
    /// </summary>
    internal double GetScriptOffsetLimit(double fontSize, double scriptSize, bool superscript) {
        GetDeviceMetrics(fontSize, LayoutDot, out double ascent, out double descent);
        GetDeviceMetrics(scriptSize, LayoutDot, out double scriptAscent, out double scriptDescent);
        double leading = 0D, scriptLeading = 0D;
        if (EastAsianLeadingRatio > 0D) {
            leading = (ascent + descent) * EastAsianLeading / 2D;
            scriptLeading = (scriptAscent + scriptDescent) * EastAsianLeading / 2D;
        }
        if (!superscript) return Math.Max(0D, DotsToHalfPoints(descent + leading) - DotsToHalfPoints(scriptDescent + scriptLeading));
        if (EastAsianLeadingRatio == 0D)
            leading = Math.Round(Math.Round(fontSize / LayoutDot, MidpointRounding.AwayFromZero) *
                Math.Max(0D, HorizontalAdvanceRatio - AscentRatio - DescentRatio), MidpointRounding.AwayFromZero);
        return Math.Max(0D, DotsToHalfPoints(ascent + leading) - DotsToHalfPoints(scriptAscent));
    }

    // Word lays out for a 600 dpi device.
    private const double LayoutDot = 72D / 600D;

    private static double DotsToHalfPoints(double dots) => Math.Round(dots * LayoutDot * 2D, MidpointRounding.AwayFromZero) / 2D;

    internal static OfficeOpenTypeLineMetrics? TryRead(byte[] data) {
        OfficeOpenTypeReader? reader = OfficeOpenTypeReader.TryCreate(data);
        if (reader == null) return null;
        int advance = reader.Ascender - reader.Descender + reader.LineGap;
        int ascent = reader.Ascender;

        // Some version-zero OS/2 tables end before the Windows metrics. Never
        // read those fields from the following table or beyond the font bytes.
        int descent = Math.Abs((int)reader.Descender);
        bool eastAsian = false, windowsLine = false;
        if (reader.TryGetTable("OS/2", out int offset, out int length)) {
            // Code page bits 17 to 21: Japanese, Chinese simplified and traditional, and the two Korean sets.
            eastAsian = length >= 82 && reader.ReadUInt16(offset) >= 1 && (reader.ReadUInt16(offset + 78) & 0x3E) != 0;
            if (length >= 78) {
                windowsLine = reader.Ascender > 0 && reader.Descender < 0;
                descent = reader.ReadUInt16(offset + 76);
                ascent = reader.ReadUInt16(offset + 74);
                // Some fonts put clipping bounds in the Windows fields. When the Windows
                // ascent alone spans the whole line and both line tables agree on a
                // gapless box above one em, keep that box and its baseline together.
                if (reader.LineGap == 0 && reader.Ascender > 0 && reader.Descender < 0 &&
                    advance > reader.UnitsPerEm && ascent >= advance &&
                    descent > -reader.Descender && reader.ReadInt16(offset + 68) == reader.Ascender &&
                    reader.ReadInt16(offset + 70) == reader.Descender && reader.ReadInt16(offset + 72) == 0) {
                    ascent = reader.Ascender;
                    descent = -reader.Descender;
                } else {
                    advance = Math.Max(advance, ascent + descent);
                }
            }
            // USE_TYPO_METRICS is defined from OS/2 version four onward, but Cambria Math sets it in version three
            // and Word follows it there. A truncated table cannot supply a gap.
            if (length >= 74 && reader.ReadUInt16(offset) >= 3 &&
                (reader.ReadUInt16(offset + 62) & 128) != 0) {
                int typoDescent = reader.ReadInt16(offset + 70);
                int typoAdvance = reader.ReadInt16(offset + 68) - typoDescent + reader.ReadInt16(offset + 72);
                if (typoAdvance > 0) {
                    windowsLine = false;
                    advance = typoAdvance;
                    ascent = reader.ReadInt16(offset + 68);
                    descent = Math.Abs(typoDescent);
                }
            }
        }
        // Apple's Times puts its glyph box in the Windows metrics, 1.7 em against a 1.0 em horizontal header. That is
        // no line height, so such a font takes the usual single-line advance with the same ascent to descent split.
        int header = reader.Ascender - reader.Descender + reader.LineGap;
        if (header > 0 && header <= reader.UnitsPerEm && advance > header * 3 / 2) {
            int usual = (int)Math.Round(reader.UnitsPerEm * 1.15D);
            int glyphBox = Math.Max(1, ascent + descent);
            ascent = (int)Math.Round(ascent * (double)usual / glyphBox);
            descent = usual - ascent;
            advance = usual;
            windowsLine = false;
        }
        double leading = eastAsian ? 2D * Math.Round((ascent + descent) * EastAsianLeading / 2D, MidpointRounding.AwayFromZero) / reader.UnitsPerEm : 0D;
        return advance > 0
            ? new OfficeOpenTypeLineMetrics(advance / (double)reader.UnitsPerEm, ascent / (double)reader.UnitsPerEm,
                descent / (double)reader.UnitsPerEm, OfficeOpenTypeDeviceMetrics.TryRead(reader),
                reader.Ascender / (double)reader.UnitsPerEm, -reader.Descender / (double)reader.UnitsPerEm,
                reader.LineGap / (double)reader.UnitsPerEm,
                reader.TryGetTable("post", out int postOffset, out int postLength) && postLength >= 16 &&
                    (reader.ReadUInt16(postOffset + 12) != 0 || reader.ReadUInt16(postOffset + 14) != 0), leading, windowsLine)
            : null;
    }
}
