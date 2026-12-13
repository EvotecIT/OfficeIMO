using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Access {
    internal static class AccessControlDrawing {
        internal static void DrawBitmap(OfficeDrawing drawing, byte[] bitmap, double x, double y, double width, double height,
            ref int remaining, CancellationToken token) {
            remaining -= bitmap.Length;
            if (remaining < 0) throw new InvalidOperationException("The drawing exceeds 16 MiB of embedded bitmaps.");
            if (!OfficeDibReader.TryDecode(bitmap, new OfficeRasterDecodeOptions { CancellationToken = token }, out var image))
                throw new InvalidDataException("Invalid embedded bitmap.");
            var placement = new OfficeImagePlacement(x, y, width, height);
            drawing.AddImage(OfficePngWriter.Encode(image!, token), "image/png", new OfficeImageProjection(placement));
        }

        // A bound text box uses the field's display defaults. This is separate
        // from expression coercion, which still requires explicit date formatting.
        internal static string DisplayText(object value, CultureInfo culture, bool bound) => value switch {
            DateTime date => AccessExpression.GeneralDate(date, culture),
            decimal amount when bound => amount.ToString("C", culture),
            _ => AccessExpression.Text(value, culture)
        };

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
