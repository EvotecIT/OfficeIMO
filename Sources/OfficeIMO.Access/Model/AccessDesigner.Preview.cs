using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    /// <summary>Controls which stored form designs are eligible for a static preview. No mode invokes events.</summary>
    public enum AccessFormPreviewMode {
        /// <summary>Require a supported form without event bindings or an attached class.</summary>
        RequireEventFree,
        /// <summary>Also allow qualified named macros and matching designer procedures. Ignore all event effects.</summary>
        StoredLayout
    }

    public sealed partial class AccessDesigner {
        /// <summary>Draws a static, unbound form in points. Buttons have no behavior.</summary>
        public OfficeDrawing CreateFormPreview(OfficeFontInfo? font = null,
            AccessFormPreviewMode mode = AccessFormPreviewMode.RequireEventFree, CancellationToken cancellationToken = default) {
            var layout = PreviewLayout(mode, cancellationToken);
            if (layout.Source != null) throw new InvalidOperationException("Supply one record for this bound form.");
            return DrawForm(layout, 1, _ => null, font, cancellationToken);
        }

        /// <summary>Draws one supplied table, SELECT, two-table join or UNION record in points, without fetching records or invoking events.</summary>
        /// <remarks>A supported combo box shows its bound key unless a matching lookup supplies display labels.</remarks>
        public OfficeDrawing CreateFormPreview(string recordSource, IReadOnlyDictionary<string, object?> row,
            CultureInfo culture, DateTime asOf, OfficeFontInfo? font = null,
            IReadOnlyList<AccessComboBoxLookup>? lookups = null, AccessFormPreviewMode mode = AccessFormPreviewMode.RequireEventFree,
            CancellationToken cancellationToken = default) {
            if (row == null) throw new ArgumentNullException(nameof(row));
            var layout = PreviewLayout(mode, cancellationToken, lookups);
            if (layout.Source == null || !layout.RecordSource!.Equals(recordSource, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Supply a record for the record source bound to this form.", nameof(recordSource));
            var context = new AccessExpressionContext(culture, asOf, row);
            context.ValidateRow(layout.RequiredFields(), 1, nameof(row));
            return DrawForm(layout, 1, _ => context, font, cancellationToken);
        }

        /// <summary>Draws a continuous form for one to 1,000 supplied records in order, with up to 10,000 control instances.</summary>
        /// <remarks>Fixed sections use the zero-based currentRecordIndex. Totals include all supplied rows.</remarks>
        public OfficeDrawing CreateContinuousFormPreview(string recordSource, IReadOnlyList<IReadOnlyDictionary<string, object?>> rows,
            CultureInfo culture, DateTime asOf, int currentRecordIndex = 0, OfficeFontInfo? font = null,
            IReadOnlyList<AccessComboBoxLookup>? lookups = null, AccessFormPreviewMode mode = AccessFormPreviewMode.RequireEventFree,
            CancellationToken cancellationToken = default) {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            var layout = PreviewLayout(mode, cancellationToken, lookups);
            if (layout.View != AccessFormView.Continuous) throw new InvalidOperationException("Select a continuous form.");
            if (layout.Source == null || !layout.RecordSource!.Equals(recordSource, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Supply rows for the record source bound to this form.", nameof(recordSource));
            int count = rows.Count;
            int details = layout.Controls.Count(c => c.Section == AccessSection.Detail);
            if (count is < 1 or > 1000 || layout.Controls.Count + (count - 1) * details > 10000)
                throw new ArgumentOutOfRangeException(nameof(rows), "Supply 1 to 1,000 rows and at most 10,000 control instances.");
            if (currentRecordIndex < 0 || currentRecordIndex >= count)
                throw new ArgumentOutOfRangeException(nameof(currentRecordIndex));
            var fields = layout.RequiredFields();
            var inputs = new AccessExpressionContext(culture, asOf);
            AccessExpressionContext Record(int index) {
                var values = rows[index] ?? throw new ArgumentException($"Missing row {index + 1}.", nameof(rows));
                var context = new AccessExpressionContext(inputs, values);
                context.ValidateRow(fields, index + 1, nameof(rows));
                return context;
            }
            return DrawForm(layout, count, Record, font, cancellationToken, currentRecordIndex);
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

        private AccessDesign PreviewLayout(AccessFormPreviewMode mode, CancellationToken cancellation, IReadOnlyList<AccessComboBoxLookup>? lookups = null) {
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
            int footerTop = layout.FormHeaderHeight + count * layout.DetailHeight;
            var drawing = new OfficeDrawing(layout.Width / twipsPerPoint, (footerTop + layout.FormFooterHeight) / twipsPerPoint);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            int remainingText = 1000000;
            int remainingImages = 16 * 1024 * 1024;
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
                DrawSection(AccessSection.Detail, layout.FormHeaderHeight + i * layout.DetailHeight, details);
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
