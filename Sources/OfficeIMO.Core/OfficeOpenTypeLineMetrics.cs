namespace OfficeIMO.Drawing;

/// <summary>Font-unit line metrics used by document layout, independently of PDF descriptor rounding.</summary>
internal readonly struct OfficeOpenTypeLineMetrics {
    private OfficeOpenTypeLineMetrics(double horizontalAdvance, double ascent, double descent, OfficeOpenTypeDeviceMetrics? deviceMetrics,
        double hheaAscent, double hheaDescent, double hheaLineGap, bool isFixedPitch = false) {
        IsFixedPitch = isFixedPitch;
        HorizontalAdvanceRatio = horizontalAdvance;
        AscentRatio = ascent;
        DescentRatio = descent;
        _deviceMetrics = deviceMetrics;
        HheaAscentRatio = hheaAscent;
        HheaDescentRatio = hheaDescent;
        HheaLineGapRatio = hheaLineGap;
    }

    private readonly OfficeOpenTypeDeviceMetrics? _deviceMetrics;
    internal double HorizontalAdvanceRatio { get; }
    internal double AscentRatio { get; }
    internal double DescentRatio { get; }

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

    internal static OfficeOpenTypeLineMetrics? TryRead(byte[] data) {
        OfficeOpenTypeReader? reader = OfficeOpenTypeReader.TryCreate(data);
        if (reader == null) return null;
        int advance = reader.Ascender - reader.Descender + reader.LineGap;
        int ascent = reader.Ascender;

        // Some version-zero OS/2 tables end before the Windows metrics. Never
        // read those fields from the following table or beyond the font bytes.
        int descent = Math.Abs((int)reader.Descender);
        if (reader.TryGetTable("OS/2", out int offset, out int length)) {
            if (length >= 78) {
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
            // USE_TYPO_METRICS is defined from OS/2 version four onward. Older
            // versions reserve this bit; a truncated table cannot supply a gap.
            if (length >= 74 && reader.ReadUInt16(offset) >= 4 &&
                (reader.ReadUInt16(offset + 62) & 128) != 0) {
                int typoDescent = reader.ReadInt16(offset + 70);
                int typoAdvance = reader.ReadInt16(offset + 68) - typoDescent + reader.ReadInt16(offset + 72);
                if (typoAdvance > 0) {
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
        }
        return advance > 0
            ? new OfficeOpenTypeLineMetrics(advance / (double)reader.UnitsPerEm, ascent / (double)reader.UnitsPerEm,
                descent / (double)reader.UnitsPerEm, OfficeOpenTypeDeviceMetrics.TryRead(reader),
                reader.Ascender / (double)reader.UnitsPerEm, -reader.Descender / (double)reader.UnitsPerEm,
                reader.LineGap / (double)reader.UnitsPerEm,
                reader.TryGetTable("post", out int postOffset, out int postLength) && postLength >= 16 &&
                    (reader.ReadUInt16(postOffset + 12) != 0 || reader.ReadUInt16(postOffset + 14) != 0))
            : null;
    }
}
