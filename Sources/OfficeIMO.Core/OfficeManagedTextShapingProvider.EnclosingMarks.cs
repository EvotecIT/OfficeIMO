namespace OfficeIMO.Drawing;

public sealed partial class OfficeManagedTextShapingProvider {
    /// <summary>Combining enclosing circle, square, diamond, screen, keycap and triangle.</summary>
    internal static bool IsEnclosingMark(int scalar) => scalar is >= 0x20DD and <= 0x20E0 or >= 0x20E2 and <= 0x20E4;

    private static bool HasUnattachedEnclosingMark(List<OfficeOpenTypeSubstitution.GlyphToken> tokens,
        OfficeOpenTypeMarkAttachment[] attachments) {
        for (int index = 0; index < tokens.Count; index++)
            if (attachments[index].ParentGlyphIndex < 0 && attachments[index].IsMark && IsEnclosingMark(tokens[index].Scalar)) return true;
        return false;
    }

    // Few text fonts anchor enclosing marks, and their outlines are drawn for one width of character. Center the
    // mark on the character by both outlines, and widen the character so that its neighbors stay outside the mark.
    private static bool TryCenterEnclosingMarks(OfficeOpenTypeReader reader, List<OfficeOpenTypeSubstitution.GlyphToken> tokens,
        OfficeOpenTypeMarkAttachment[] attachments, OfficeOpenTypeGlyphPositioning[] positions, CancellationToken cancellationToken) {
        int parent = -1;
        for (int index = 0; index < tokens.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (OfficeManagedTextShaper.IsNonPaintingControl(tokens[index].Scalar)) continue;
            if (!attachments[index].IsMark) { parent = index; continue; }
            if (attachments[index].ParentGlyphIndex >= 0 || !IsEnclosingMark(tokens[index].Scalar)) continue;
            if (parent < 0 || tokens[parent].ClusterStart != tokens[index].ClusterStart
                || !TryReadGlyphBox(reader, tokens[parent].GlyphId, out GlyphBox letter)
                || !TryReadGlyphBox(reader, tokens[index].GlyphId, out GlyphBox mark)) return false;
            OfficeOpenTypeGlyphPositioning position = positions[parent];
            int width = checked(reader.AdvanceWidth(tokens[parent].GlyphId) + position.XAdvance);
            int centerX = (letter.Left + letter.Right) / 2;
            int half = (mark.Right - mark.Left + 1) / 2;
            int before = Math.Max(0, half - centerX), after = Math.Max(0, centerX + half - width);
            positions[parent] = new OfficeOpenTypeGlyphPositioning(checked(position.XPlacement + before),
                checked(position.XAdvance + before + after), position.YPlacement, position.YAdvance);
            attachments[index] = new OfficeOpenTypeMarkAttachment(parent, centerX - (mark.Left + mark.Right) / 2,
                (letter.Bottom + letter.Top) / 2 - (mark.Bottom + mark.Top) / 2, isMark: true);
        }
        return true;
    }

    private readonly record struct GlyphBox(int Left, int Bottom, int Right, int Top);

    private static bool TryReadGlyphBox(OfficeOpenTypeReader reader, int glyphId, out GlyphBox box) {
        box = default;
        if (glyphId < 0 || glyphId >= reader.GlyphCount || !reader.TryGetTable("head", out int head, out int headLength) || headLength < 52
            || !reader.TryGetTable("loca", out int loca, out int locaLength) || !reader.TryGetTable("glyf", out int glyf, out int glyfLength)) return false;
        bool wide = reader.ReadInt16(head + 50) != 0;
        int size = wide ? 4 : 2;
        if (locaLength < checked((glyphId + 2) * size)) return false;
        long Offset(int index) => wide ? reader.ReadUInt32(loca + index * 4) : reader.ReadUInt16(loca + index * 2) * 2L;
        long start = Offset(glyphId), end = Offset(glyphId + 1);
        if (end - start < 10 || end > glyfLength) return false;
        int glyph = glyf + (int)start;
        box = new GlyphBox(reader.ReadInt16(glyph + 2), reader.ReadInt16(glyph + 4), reader.ReadInt16(glyph + 6), reader.ReadInt16(glyph + 8));
        return box.Right > box.Left && box.Top > box.Bottom;
    }
}
