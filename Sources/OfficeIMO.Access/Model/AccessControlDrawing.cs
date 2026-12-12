using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    internal static class AccessControlDrawing {
        internal static void DrawCheckBox(OfficeDrawing drawing, double x, double y, double width, double height, bool selected) {
            double side = Math.Min(12, Math.Min(width, height));
            x += (width - side) / 2;
            y += (height - side) / 2;
            var frame = OfficeShape.Rectangle(side, side);
            frame.FillColor = OfficeColor.White;
            frame.StrokeColor = OfficeColor.FromRgb(96, 110, 124);
            frame.StrokeWidth = side / 16;
            drawing.AddShape(frame, x, y);
            if (!selected) return;
            var mark = OfficeShape.Path(side, side, OfficePathCommand.MoveTo(side * .18, side * .51),
                OfficePathCommand.LineTo(side * .42, side * .75), OfficePathCommand.LineTo(side * .84, side * .22));
            mark.StrokeColor = OfficeColor.FromRgb(32, 43, 54);
            mark.StrokeWidth = side / 8;
            drawing.AddShape(mark, x, y);
        }
    }
}
