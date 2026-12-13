using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        /// <summary>Draws a static form preview in points. No records are fetched, no events run and buttons have no behavior.</summary>
        /// <param name="rows">One record for a single form, one to 1,000 for a continuous form, or null for an unbound form. Names match the table or query behind the form.</param>
        /// <param name="options">Culture, time, font, lookups and event policy.</param>
        /// <param name="cancellationToken">Cancels the preview.</param>
        /// <remarks>Totals in the form header and footer include every supplied row. A preview holds up to 10,000 control instances.</remarks>
        public OfficeDrawing CreateFormPreview(IEnumerable<IReadOnlyDictionary<string, object?>>? rows = null,
            AccessPreviewOptions? options = null, CancellationToken cancellationToken = default) {
            var settings = AccessPreviewOptions.Copy(options);
            var layout = PreviewLayout(settings.Mode, cancellationToken, settings.Lookups);
            if (layout.Source == null) {
                if (rows != null) throw new ArgumentException("This form has no record source.", nameof(rows));
                return DrawForm(layout, 1, _ => null, settings.Font, cancellationToken);
            }
            if (rows == null) throw new ArgumentNullException(nameof(rows), $"Supply records from '{layout.RecordSource}' for this bound form.");
            bool single = layout.View == AccessFormView.Single;
            var records = rows.Take(single ? 2 : 1001).ToArray();
            if (single && records.Length != 1)
                throw new ArgumentException("This form shows one record at a time. Supply one row.", nameof(rows));
            int details = layout.Controls.Count(c => c.Section == AccessSection.Detail);
            if (records.Length is < 1 or > 1000 || layout.Controls.Count + (records.Length - 1) * details > 10000)
                throw new ArgumentOutOfRangeException(nameof(rows), "Supply 1 to 1,000 rows and at most 10,000 control instances.");
            if (settings.CurrentRecordIndex < 0 || settings.CurrentRecordIndex >= records.Length)
                throw new ArgumentOutOfRangeException(nameof(options), "CurrentRecordIndex must select one of the supplied rows.");
            var fields = layout.RequiredFields();
            var inputs = settings.CreateContext();
            AccessExpressionContext Record(int index) {
                var values = records[index] ?? throw new ArgumentException($"Missing row {index + 1}.", nameof(rows));
                var context = new AccessExpressionContext(inputs, values);
                context.ValidateRow(fields, index + 1, nameof(rows));
                return context;
            }
            return DrawForm(layout, records.Length, Record, settings.Font, cancellationToken, settings.CurrentRecordIndex);
        }

        internal bool HasPreviewLayout(bool report) {
            if (Definition == null) return false;
            try {
                if (report) PrepareReport();
                else AccessDesignReader.ReadForPreview(this);
                return true;
            } catch (Exception ex) when (ex is NotSupportedException or ArgumentException or FormatException or InvalidOperationException) {
                return false;
            }
        }

        private AccessDesign PreviewLayout(AccessPreviewMode mode, CancellationToken cancellation, IReadOnlyList<AccessComboBoxLookup>? lookups = null) {
            EnsureAttached();
            cancellation.ThrowIfCancellationRequested();
            if (!Document.Forms.Contains(this)) throw new InvalidOperationException("Select a form.");
            if (Document.Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12 or AccessFormatProfile.Ace14))
                throw new NotSupportedException("Static form previews require Jet 4, ACE 12 or a supported ACE 14 desktop form.");
            return AccessDesignReader.ReadForPreview(this, lookups, mode, cancellation);
        }

        private static OfficeDrawing DrawForm(AccessDesign layout, int count, Func<int, AccessExpressionContext?> record, OfficeFontInfo? font,
            CancellationToken cancellation, int currentRecordIndex = 0) {
            const double twipsPerPoint = 20;
            int footerTop = layout.FormHeaderHeight + count * layout.DetailHeightTwips;
            var drawing = new OfficeDrawing(layout.WidthTwips / twipsPerPoint, (footerTop + layout.FormFooterHeight) / twipsPerPoint);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            int remainingText = 1000000;
            int remainingImages = AccessControlDrawing.BitmapBudget;
            var aggregates = layout.Controls.Where(c => c.Expression?.HasAggregate == true).Select(c => c.Expression!).ToArray();
            var totals = aggregates.Length == 0 ? null : new AccessAggregateScope.Group(aggregates, cancellation);
            AccessExpressionContext? current = null;
            // Keep only bounded display values so even a header total needs just one pass over caller records.
            var details = new Queue<(string? Text, bool Right, bool Checked)>();
            for (int i = 0; i < count; i++) {
                cancellation.ThrowIfCancellationRequested();
                var row = record(i);
                if (i == currentRecordIndex) current = row;
                totals?.Add(row!);
                Capture(AccessSection.Detail, row, details);
            }
            if (totals != null) current = new AccessExpressionContext(current!, totals.Finish());
            var fixedValues = new Queue<(string? Text, bool Right, bool Checked)>();
            if (layout.FormHeaderHeight > 0) {
                Capture(AccessSection.FormHeader, current, fixedValues);
                DrawSection(AccessSection.FormHeader, 0, fixedValues);
            }
            for (int i = 0; i < count; i++)
                DrawSection(AccessSection.Detail, layout.FormHeaderHeight + i * layout.DetailHeightTwips, details);
            if (layout.FormFooterHeight > 0) {
                Capture(AccessSection.FormFooter, current, fixedValues);
                DrawSection(AccessSection.FormFooter, footerTop, fixedValues);
            }
            return drawing;

            void Capture(AccessSection section, AccessExpressionContext? context, Queue<(string?, bool, bool)> values) {
                foreach (var control in layout.Controls) {
                    cancellation.ThrowIfCancellationRequested();
                    if (control.Section != section) continue;
                    object? value = control.Caption;
                    if (control.Expression != null) value = control.Expression.Evaluate(context!);
                    else if (control.Field != null) value = context!.Resolve(control.Output ?? layout.OutputName(control.Field));
                    if (control.Kind == 111 && value is int key && layout.PreviewLookups.TryGetValue(control.Name, out var lookup)) value = lookup.Resolve(key);
                    string? text = value == null || control.Kind == 106 ? null :
                        AccessControlDrawing.DisplayText(value, context?.Culture ?? CultureInfo.InvariantCulture, control.Field != null);
                    remainingText -= text?.Length ?? 0;
                    if (remainingText < 0) throw new InvalidOperationException("The form preview exceeds one million text characters.");
                    values.Enqueue((text, value is int or float or double or decimal or DateTime, value is true));
                }
            }

            void DrawSection(AccessSection section, int offsetTwips, Queue<(string? Text, bool Right, bool Checked)> values) {
                foreach (var control in layout.Controls) {
                    cancellation.ThrowIfCancellationRequested();
                    if (control.Section != section) continue;
                    var display = values.Dequeue();
                    double x = control.Left / twipsPerPoint, y = (offsetTwips + control.Top) / twipsPerPoint;
                    double width = Math.Min(control.Width / twipsPerPoint, drawing.Width - x);
                    double height = Math.Min(control.Height / twipsPerPoint, drawing.Height - y);
                    if (control.Kind == 103) {
                        AccessControlDrawing.DrawBitmap(drawing, control.Bitmap!, x, y, width, height, ref remainingImages, cancellation);
                        continue;
                    }
                    if (control.Kind == 106) {
                        AccessControlDrawing.DrawCheckBox(drawing, x, y, width, height, display.Checked);
                        continue;
                    }
                    bool button = control.Kind == 104;
                    if (button || control.Kind is 109 or 111) {
                        var frame = OfficeShape.Rectangle(width, height);
                        frame.FillColor = button ? OfficeColor.FromRgb(231, 236, 241) : OfficeColor.White;
                        frame.StrokeColor = OfficeColor.FromRgb(135, 148, 160);
                        frame.StrokeWidth = 0.6;
                        drawing.AddShape(frame, x, y);
                    }
                    if (control.Kind == 111) {
                        double side = Math.Min(12, Math.Min(width / 3, height));
                        var arrow = OfficeShape.Path(side, side, OfficePathCommand.MoveTo(side * .25, side * .4),
                            OfficePathCommand.LineTo(side * .5, side * .65), OfficePathCommand.LineTo(side * .75, side * .4));
                        arrow.StrokeColor = OfficeColor.FromRgb(32, 43, 54);
                        arrow.StrokeWidth = side / 10;
                        width -= side;
                        drawing.AddShape(arrow, x + width, y + (height - side) / 2);
                    }
                    string? text = display.Text;
                    if (text == null || text.Length == 0) continue;
                    var alignment = button ? OfficeTextAlignment.Center :
                        display.Right ? OfficeTextAlignment.Right : OfficeTextAlignment.Left;
                    double inset = control.Kind == 100 ? 0 : Math.Min(3, width / 4);
                    drawing.AddClippedText(text, x, y, width, height, x, y, OfficeClipPath.Rectangle(width, height),
                        font ?? OfficeFontInfo.Default, OfficeColor.FromRgb(32, 43, 54), alignment,
                        verticalAlignment: OfficeTextVerticalAlignment.Center, padding: new OfficeTextPadding(inset, 0, inset, 0));
                }
            }
        }
    }
}
