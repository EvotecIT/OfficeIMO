using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        /// <summary>Draws a static, unbound form in points. Buttons have no behavior.</summary>
        public OfficeDrawing CreateFormPreview(OfficeFontInfo? font = null, CancellationToken cancellationToken = default) {
            var layout = PreviewLayout(cancellationToken);
            if (layout.Source != null) throw new InvalidOperationException("Supply one record for this bound form.");
            return DrawForm(layout, 1, _ => null, font, cancellationToken);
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
            return DrawForm(layout, 1, _ => context, font, cancellationToken);
        }

        /// <summary>Draws a continuous form for one to 1,000 supplied records in order, with up to 10,000 control instances.</summary>
        public OfficeDrawing CreateContinuousFormPreview(string recordSource, IReadOnlyList<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, OfficeFontInfo? font = null, CancellationToken cancellationToken = default) {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            var layout = PreviewLayout(cancellationToken);
            if (layout.View != AccessFormView.Continuous) throw new InvalidOperationException("Select a continuous form.");
            if (layout.Source == null || !layout.RecordSource!.Equals(recordSource, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Supply rows for the record source bound to this form.", nameof(recordSource));
            int count = rows.Count;
            int details = layout.Controls.Count(c => c.Section == AccessSection.Detail);
            if (count is < 1 or > 1000 || layout.Controls.Count + (count - 1) * details > 10000)
                throw new ArgumentOutOfRangeException(nameof(rows), "Supply 1 to 1,000 rows and at most 10,000 control instances.");
            var fields = layout.RequiredFields();
            var inputs = new AccessExpressionContext(culture, asOf);
            AccessExpressionContext Record(int index) {
                var values = rows[index] ?? throw new ArgumentException($"Missing row {index + 1}.", nameof(rows));
                var context = new AccessExpressionContext(inputs, values);
                context.ValidateRow(fields, index + 1, nameof(rows));
                return context;
            }
            return DrawForm(layout, count, Record, font, cancellationToken);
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

        private static OfficeDrawing DrawForm(AccessDesign layout, int count, Func<int, AccessExpressionContext?> record, OfficeFontInfo? font,
            CancellationToken cancellation) {
            const double twipsPerPoint = 20;
            int footerTop = layout.FormHeaderHeight + count * layout.DetailHeight;
            var drawing = new OfficeDrawing(layout.Width / twipsPerPoint, (footerTop + layout.FormFooterHeight) / twipsPerPoint);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            int remainingText = 1000000;
            if (layout.FormHeaderHeight > 0)
                DrawSection(drawing, layout, AccessSection.FormHeader, 0, null, font, ref remainingText, cancellation);
            for (int i = 0; i < count; i++) {
                cancellation.ThrowIfCancellationRequested();
                DrawSection(drawing, layout, AccessSection.Detail, layout.FormHeaderHeight + i * layout.DetailHeight,
                    record(i), font, ref remainingText, cancellation);
            }
            if (layout.FormFooterHeight > 0)
                DrawSection(drawing, layout, AccessSection.FormFooter, footerTop, null, font, ref remainingText, cancellation);
            return drawing;
        }

        private static void DrawSection(OfficeDrawing drawing, AccessDesign layout, AccessSection section, int offsetTwips,
            AccessExpressionContext? context, OfficeFontInfo? font, ref int remainingText, CancellationToken cancellation) {
            const double twipsPerPoint = 20;
            foreach (var control in layout.Controls) {
                cancellation.ThrowIfCancellationRequested();
                if (control.Section != section) continue;
                double x = control.Left / twipsPerPoint, y = (offsetTwips + control.Top) / twipsPerPoint;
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
