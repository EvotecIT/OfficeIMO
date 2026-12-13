using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessReportPage {
        // Access uses nominal advances for the fixed report controls. Preserve that
        // choice on each run so downstream exporters need no document-wide override.
        private static readonly OfficeTextFeatureSettings ReportFeatures = OfficeTextFeatureSettings.Default.With("kern", 0);

        /// <summary>Draws the page in points, with clipped text, embedded images and inert check boxes.</summary>
        public OfficeDrawing CreateDrawing(CancellationToken cancellationToken = default) => CreateDrawing(null, cancellationToken);

        internal OfficeDrawing CreateDrawing(OfficeFontInfo? font, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            const double twips = 20;
            var drawing = new OfficeDrawing(Settings.WidthTwips / twips, Settings.HeightTwips / twips);
            var paper = OfficeShape.Rectangle(drawing.Width, drawing.Height);
            paper.FillColor = OfficeColor.White;
            drawing.AddShape(paper, 0, 0);
            font ??= DefaultFont;
            int remaining = 1000000;
            int remainingImages = AccessControlDrawing.BitmapBudget;
            foreach (var placement in Sections) {
                var section = placement.Content;
                foreach (var control in section.Layout.Children) {
                    cancellationToken.ThrowIfCancellationRequested();
                    double x = (placement.LeftTwips + control.LeftTwips!.Value) / twips;
                    double y = (placement.TopTwips + control.LayoutTop) / twips;
                    double width = Math.Min(control.WidthTwips!.Value / twips, drawing.Width - x);
                    double height = Math.Min(control.HeightTwips!.Value / twips, drawing.Height - y);
                    if (control.NativeKind == 103) {
                        var imagePlacement = new OfficeImagePlacement(x, y, width, height);
                        drawing.AddImageShared(control.ReportPng(ref remainingImages, cancellationToken), "image/png",
                            new OfficeImageProjection(imagePlacement));
                        continue;
                    }
                    var value = section.Values[control.Name!];
                    if (control.NativeKind == 106) {
                        DrawPrintedCheckBox(drawing, x, y, width, height, value is true);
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
                        // Access prints thin filled strips starting at the control
                        // edge. Center a hairline one twip inside that first strip.
                        drawing.AddShape(frame, Math.Min(x + 1 / twips, drawing.Width - width),
                            Math.Min(y + 1 / twips, drawing.Height - height));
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
                    var content = new OfficeDrawing(width, height);
                    content.AddStyledText(text, 0, 0, width, height, font, _textColor,
                        alignRight ? OfficeTextAlignment.Right : OfficeTextAlignment.Left, null, OfficeTextVerticalAlignment.Top,
                        rotationDegrees: 0, rotationCenterX: null, rotationCenterY: null, wrapText: false, shrinkToFit: false,
                        stackedText: false, flipHorizontal: false, flipVertical: false,
                        padding: new OfficeTextPadding(inset, Math.Min(1, height / 4), rightInset, 0), paragraphIndent: null,
                        underlineStyle: OfficeTextDecorationStyle.None, strikethroughStyle: OfficeTextDecorationStyle.None,
                        baseline: OfficeTextBaseline.Normal, baselineLevel: 0, baselineScale: 1, baselineOffset: 0,
                        featureSettings: ReportFeatures);
                    drawing.AddClippedDrawing(content, x, y, OfficeClipPath.Rectangle(width, height));
                }
            }
            return drawing;
        }

        // Access 16 prints a fixed square at the control origin, independent
        // of any extra layout space. Coordinates are in points.
        private static void DrawPrintedCheckBox(OfficeDrawing drawing, double x, double y, double width, double height, bool selected) {
            double side = Math.Min(8.25, Math.Min(width, height));
            var frame = OfficeShape.Rectangle(side, side);
            frame.FillColor = OfficeColor.White;
            frame.StrokeColor = OfficeColor.FromRgb(0, 0, 0);
            frame.StrokeHairline = true;
            frame.StrokeWidth = .75;
            drawing.AddShape(frame, x, y);
            if (!selected) return;
            var mark = OfficeShape.Path(side, side, OfficePathCommand.MoveTo(side * .20, side * .52),
                OfficePathCommand.LineTo(side * .39, side * .81), OfficePathCommand.LineTo(side * .81, side * .29));
            mark.StrokeColor = OfficeColor.FromRgb(0, 0, 0);
            mark.StrokeWidth = side * .195;
            drawing.AddShape(mark, x, y);
        }
    }
}
