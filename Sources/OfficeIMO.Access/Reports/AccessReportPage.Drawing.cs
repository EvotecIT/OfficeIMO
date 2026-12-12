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
                    double x = (Settings.LeftMargin + control.Left!.Value) / twips;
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
                        frame.StrokeColor = OfficeColor.FromRgb(128, 128, 128);
                        frame.StrokeWidth = 0.5;
                        drawing.AddShape(frame, x, y);
                    }
                    if (value == null) continue;
                    string text = AccessExpression.Text(value, _culture);
                    if (text.Length == 0) continue;
                    remaining -= text.Length;
                    if (remaining < 0) throw new InvalidOperationException("The report drawing exceeds one million text characters.");
                    bool numeric = value is int or double or decimal && (section.Section != AccessSection.Detail ||
                        control.ControlSource?.StartsWith("=", StringComparison.Ordinal) != true);
                    double inset = Math.Min(0.5, width / 4);
                    drawing.AddClippedText(text, x, y, width, height, x, y, OfficeClipPath.Rectangle(width, height),
                        font, OfficeColor.FromRgb(0, 0, 0), numeric ? OfficeTextAlignment.Right : OfficeTextAlignment.Left,
                        verticalAlignment: OfficeTextVerticalAlignment.Top, padding: new OfficeTextPadding(inset, Math.Min(1, height / 4), inset, 0));
                }
            }
            return drawing;
        }
    }
}
