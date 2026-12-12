using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPage {
        /// <summary>Draws the supplied-data page in points, with clipped text and inert check boxes. Defaults to Arial 8.</summary>
        public OfficeDrawing CreateDrawing(OfficeFontInfo? font = null, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            const double twips = 20;
            var drawing = new OfficeDrawing(Settings.Width / twips, Settings.Height / twips);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            font ??= new OfficeFontInfo("Arial", 8);
            int remaining = 1000000;
            foreach (var placement in Sections) {
                var section = placement.Content;
                foreach (var control in section.Layout.Children) {
                    cancellationToken.ThrowIfCancellationRequested();
                    double x = (placement.Left + control.Left!.Value) / twips;
                    double y = (placement.Top + control.Top!.Value) / twips;
                    double width = Math.Min(control.Width!.Value / twips, drawing.Width - x);
                    double height = Math.Min(control.Height!.Value / twips, drawing.Height - y);
                    var value = section.Values[control.Name!];
                    if (control.NativeKind == 106) {
                        AccessControlDrawing.DrawCheckBox(drawing, x, y, width, height, value is true);
                        continue;
                    }
                    if (control.NativeKind == 109) {
                        var frame = OfficeShape.Rectangle(width, height);
                        frame.FillColor = OfficeColor.White;
                        // Keep one device pixel at every raster scale. Vector consumers
                        // without hairline support use the 96 dpi fallback width.
                        frame.StrokeHairline = true;
                        frame.StrokeColor = OfficeColor.FromRgb(0, 0, 0);
                        frame.StrokeWidth = 72d / 96;
                        drawing.AddShape(frame, x, y);
                    }
                    if (value == null) continue;
                    bool bound = control.ControlSource != null && !control.ControlSource.StartsWith("=", StringComparison.Ordinal);
                    string text = AccessControlDrawing.DisplayText(value, _culture, bound);
                    if (text.Length == 0) continue;
                    remaining -= text.Length;
                    if (remaining < 0) throw new InvalidOperationException("The report drawing exceeds one million text characters.");
                    bool alignRight = value is int or float or double or decimal or DateTime && (section.Section != AccessSection.Detail || bound);
                    double inset = Math.Min(0.5, width / 4);
                    // Access 16 reserves another 105 twips at the right of a bound
                    // Currency value, including zero and negative values (Arial 8).
                    double rightInset = bound && value is decimal
                        ? Math.Min(inset + 105 / twips, width / 2)
                        : inset;
                    drawing.AddClippedText(text, x, y, width, height, x, y, OfficeClipPath.Rectangle(width, height),
                        font, OfficeColor.FromRgb(0, 0, 0), alignRight ? OfficeTextAlignment.Right : OfficeTextAlignment.Left,
                        verticalAlignment: OfficeTextVerticalAlignment.Top, padding: new OfficeTextPadding(inset, Math.Min(1, height / 4), rightInset, 0));
                }
            }
            return drawing;
        }
    }
}
