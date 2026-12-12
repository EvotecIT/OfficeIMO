using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        /// <summary>Draws a static, unbound Detail section in points. Buttons have no behavior.</summary>
        public OfficeDrawing CreateFormPreview(OfficeFontInfo? font = null, CancellationToken cancellationToken = default) {
            var layout = PreviewLayout(cancellationToken);
            if (layout.Source != null) throw new InvalidOperationException("Supply one record for this bound form.");
            return DrawForm(layout, null, font, cancellationToken);
        }

        /// <summary>Draws one supplied table or SELECT record in points, without fetching records or invoking events.</summary>
        public OfficeDrawing CreateFormPreview(string recordSource, IReadOnlyDictionary<string, object?> row,
            CultureInfo culture, DateTime asOf, OfficeFontInfo? font = null, CancellationToken cancellationToken = default) {
            if (row == null) throw new ArgumentNullException(nameof(row));
            var layout = PreviewLayout(cancellationToken);
            if (layout.Source == null || !layout.RecordSource!.Equals(recordSource, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Supply a record for the record source bound to this form.", nameof(recordSource));
            var context = new AccessExpressionContext(culture, asOf, row);
            context.ValidateRow(layout.RequiredFields(), 1, nameof(row));
            return DrawForm(layout, context, font, cancellationToken);
        }

        internal bool HasPreviewLayout() {
            if (Definition == null) return false;
            try {
                AccessDesignReader.ReadForPreview(this);
                return true;
            } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or FormatException or InvalidOperationException) {
                return false;
            }
        }

        private AccessDesign PreviewLayout(CancellationToken cancellation) {
            EnsureAttached();
            cancellation.ThrowIfCancellationRequested();
            if (!Document.Forms.Contains(this)) throw new InvalidOperationException("Select a form.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12))
                throw new NotSupportedException("Static form previews require Jet 4 or ACE 12.");
            return AccessDesignReader.ReadForPreview(this);
        }

        private static OfficeDrawing DrawForm(AccessDesign layout, AccessExpressionContext? context, OfficeFontInfo? font,
            CancellationToken cancellation) {
            const double twipsPerPoint = 20;
            var drawing = new OfficeDrawing(layout.Width / twipsPerPoint, layout.DetailHeight / twipsPerPoint);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            int remainingText = 1000000;
            foreach (var control in layout.Controls) {
                cancellation.ThrowIfCancellationRequested();
                double x = control.Left / twipsPerPoint, y = control.Top / twipsPerPoint;
                double width = Math.Min(control.Width / twipsPerPoint, drawing.Width - x);
                double height = Math.Min(control.Height / twipsPerPoint, drawing.Height - y);
                if (control.Kind == 106) {
                    DrawCheckBox(drawing, x, y, width, height, context!.Resolve(control.Field!.Name) is true);
                    continue;
                }
                bool button = control.Kind == 104;
                if (button || control.Kind == 109) {
                    var frame = OfficeShape.Rectangle(width, height);
                    frame.FillColor = button ? OfficeColor.FromRgb(231, 236, 241) : OfficeColor.White;
                    frame.StrokeColor = OfficeColor.FromRgb(135, 148, 160);
                    frame.StrokeWidth = 0.6;
                    drawing.AddShape(frame, x, y);
                }
                object? value = control.Caption;
                if (control.Expression != null) value = control.Expression.Evaluate(context!);
                else if (control.Field != null) value = context!.Resolve(control.Field.Name);
                if (value == null) continue;
                string text = AccessExpression.Text(value, context?.Culture ?? CultureInfo.InvariantCulture);
                if (text.Length == 0) continue;
                remainingText -= text.Length;
                if (remainingText < 0) throw new InvalidOperationException("The form preview exceeds one million text characters.");
                var alignment = button ? OfficeTextAlignment.Center :
                    value is int or double ? OfficeTextAlignment.Right : OfficeTextAlignment.Left;
                double inset = control.Kind == 100 ? 0 : Math.Min(3, width / 4);
                drawing.AddClippedText(text, x, y, width, height, x, y, OfficeClipPath.Rectangle(width, height),
                    font ?? OfficeFontInfo.Default, OfficeColor.FromRgb(32, 43, 54), alignment,
                    verticalAlignment: OfficeTextVerticalAlignment.Center, padding: new OfficeTextPadding(inset, 0, inset, 0));
            }
            return drawing;
        }

        private static void DrawCheckBox(OfficeDrawing drawing, double x, double y, double width, double height, bool selected) {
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
