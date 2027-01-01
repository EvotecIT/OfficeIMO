namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    internal readonly record struct DrawingAnchor(int EndSection, int Right, int Bottom, int Placement, int Options);

    internal static DrawingAnchor ReadDrawingAnchor(CrystalRecordReader drawing, CrystalRecordReader source) {
        int section = drawing.ReadUInt16();
        int right = drawing.ReadWideNarrow();
        int bottom = drawing.ReadWideNarrow();
        Require(drawing.Remaining == 2 && source.Remaining == 2, "Drawing endpoint or options");
        return new DrawingAnchor(section, right, bottom, drawing.ReadUInt16(), source.ReadUInt16());
    }

    internal static void ReadDrawingTail(CrystalRecordReader geometry, bool shortGeometry) {
        Require(geometry.Consume([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0]) &&
            (shortGeometry ? geometry.Remaining == 0
                : geometry.Matches([255, 255, 255, 255, 255, 255, 255, 255])), "Drawing object metadata");
    }

    internal static (int Color, int Stroke, bool Dotted) ReadLineStroke(CrystalRecordReader border,
        bool vertical, bool footerRule, bool versionFourteen) {
        int edges = border.ReadSignedInt32();
        bool supportedStyle = vertical ? edges == 0x01000000 : edges is 0x00000100 or 0x00000400;
        Require(supportedStyle && border.Consume([0, 0, 0, 0, 0, 0]), "Customized drawing line");
        int color = border.ReadSignedInt32();
        // Crystal 14 can prefix the BGR stroke with an opaque alpha byte.
        bool opaqueColor = versionFourteen && !vertical && (uint)color >> 24 == 0xff;
        bool supportedColor = vertical && !footerRule ? color == 0 : color is >= 0 and <= 0xffffff || opaqueColor;
        Require(supportedColor && border.ReadSignedInt32() == -1, "Drawing line color or fill");
        int stroke = border.ReadInt32();
        Require(border.Matches([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), "Extended drawing stroke");
        return (ToRgb(color & 0xffffff), stroke, edges == 0x00000400);
    }

    internal static (bool Outlined, int Color, int Fill, int Stroke, int Radius) ReadBoxPaint(CrystalRecordReader border) {
        int edges = border.ReadSignedInt32();
        Require(edges is 0 or 0x01010101 && border.Consume([0, 0, 0, 0, 0, 0]), "Filled box stroke or shadow");
        int color = border.ReadInt32();
        Require(edges == 0 ? color == 0 : color <= 0xffffff, "Filled box stroke color");
        int fill = border.ReadSignedInt32();
        int stroke = border.ReadInt32();
        Require(border.ReadNarrow() == 1 && border.ReadUInt16() == 0 && border.ReadNarrow() == 1, "Filled box fill or shape");
        int radius = border.ReadWideNarrow();
        Require(radius == border.ReadWideNarrow() && border.ReadInt32() == 0 && border.Remaining == 0, "Filled box rounding");
        return (edges != 0, ToRgb(color), fill, stroke, radius);
    }

    internal static bool ReadDrawingSizeOptions(CrystalRecordReader format, bool box) {
        if (box && format.Remaining == FitToBoxObjectFormatTail.Length) {
            Require(format.Matches(FitToBoxObjectFormatTail), "Drawing sizing options");
            return true;
        }
        Require(format.Consume(AnchoredObjectFormatTail) &&
            (format.Remaining == 0 || box && format.Matches([0, 0])), "Drawing sizing options");
        return false;
    }
}
