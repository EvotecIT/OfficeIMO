using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    // Fills, lines and shadows.
    internal sealed partial class LegacyXlsShapeWriter {
        private void AddFill(OfficeArtPropertyTableWriter table, OfficeXmlNode properties, ExcelPartRef part, bool isConnector, Placement placement) {
            OfficeShapeFill? fill = isConnector ? null : ExcelDrawingShapeReader.ReadFill(properties, _workbookPart, part, out bool unresolved) is { } read ? read
                : unresolved ? Unresolved() : null;
            if (fill == null || fill.Kind == OfficeShapeFillKind.None) {
                OfficeArtPaintWriter.AddNoFill(table);
                return;
            }
            OfficeXmlNode direct = FindFill(properties);
            if (direct.IsNone && IsThemeFormatted(properties, "fillRef", "fillStyleLst", static style => style.LocalName != "solidFill")) Approximate("gradient fills of the workbook theme, which become one color");
            bool rotates = direct.BooleanAttribute("rotWithShape") ?? true;
            switch (fill.Kind) {
                case OfficeShapeFillKind.Solid:
                    OfficeArtPaintWriter.AddSolidFill(table, fill.Color);
                    return;
                case OfficeShapeFillKind.LinearGradient:
                    OfficeGradientStop[] stops = fill.GradientStops.OrderBy(static stop => stop.Offset).ToArray();
                    if (OfficeArtPaintWriter.TryAddLinearGradient(table, stops, fill.GradientAngleDegrees, direct.Child(A, "lin").BooleanAttribute("scaled") == true, rotates)) return;
                    AddPaintedFill(table, fill, rotates, placement, default, string.Empty);
                    return;
                case OfficeShapeFillKind.PathGradient:
                    AddPaintedFill(table, fill, rotates, placement, direct.Child(A, "path"), properties.Child(A, "prstGeom").Attribute("prst") ?? "rect");
                    return;
                case OfficeShapeFillKind.Pattern:
                    AddImage(table, CreatePatternTile(fill), "image/png", OfficeArtPaintWriter.PatternFill, 1D, rotates, fill);
                    return;
                default:
                    ReportLostPictureFill(direct);
                    AddImage(table, fill.ImageBytes ?? Array.Empty<byte>(), fill.ImageContentType ?? string.Empty,
                        fill.Tile ? OfficeArtPaintWriter.TextureFill : OfficeArtPaintWriter.PictureFill, fill.Opacity ?? 1D, rotates);
                    return;
            }

            OfficeShapeFill? Unresolved() {
                Approximate("fills with colors that can't be found in the workbook theme");
                return null;
            }
        }

        // The fill a shape has itself or takes from its group.
        private static OfficeXmlNode FindFill(OfficeXmlNode properties) {
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.Is(A, "grpFill")) return properties.Parent.Parent.Is(Xdr, "grpSp") ? FindFill(properties.Parent.Parent.Child(Xdr, "grpSpPr")) : default;
                if (child.NamespaceId == A && child.LocalName.EndsWith("Fill", StringComparison.Ordinal)) return child;
            }
            return default;
        }

        private void AddImage(OfficeArtPropertyTableWriter table, byte[] bytes, string contentType, uint fillType, double opacity, bool rotates, OfficeShapeFill? pattern = null) {
            int image = LegacyXlsPictureWriter.StoreRasterImage(_sheet, bytes, contentType, _images);
            if (image == 0) {
                LegacyXlsPictureWriter.Omit(_sheet, _images.IsFull ? $"more than {LegacyXlsImageStore.MaximumImages:N0} different images in a workbook" : "the image format of a picture that fills a shape");
                OfficeArtPaintWriter.AddNoFill(table);
                return;
            }
            if (pattern != null) OfficeArtPaintWriter.AddPatternFill(table, checked((uint)image), pattern.Color, pattern.BackgroundColor, rotates);
            else OfficeArtPaintWriter.AddPictureFill(table, fillType, checked((uint)image), opacity, rotates);
        }

        // A gradient the format can't describe is stored as it looks.
        private void AddPaintedFill(OfficeArtPropertyTableWriter table, OfficeShapeFill fill, bool rotates, Placement placement, OfficeXmlNode path, string preset) {
            double width = Math.Max(1D, placement.Width / EmusPerPoint), height = Math.Max(1D, placement.Height / EmusPerPoint);
            double scale = Math.Min(96D / 72D, LongestPaintedSide / Math.Max(width, height));
            OfficeShape area = OfficeShape.Rectangle(width, height);
            area.StrokeColor = null;
            area.StrokeWidth = 0D;
            ExcelRangeImageRenderer.ApplyGradientFill(area, fill);
            bool isRectangular = false;
            double left = Share("l"), top = Share("t"), right = Share("r"), bottom = Share("b");
            if (path.Exists && area.FillRadialGradient is { } radial) {
                isRectangular = fill.GradientPath == OfficeGradientPathShape.Rectangle || fill.GradientPath == OfficeGradientPathShape.Shape && preset == "rect";
                // Circles grow until they reach the farthest corner, or the edge of an ellipse.
                bool isEllipse = fill.GradientPath == OfficeGradientPathShape.Shape && preset == "ellipse";
                double x = Math.Max(0D, Math.Min(1D, (left + 1D - right) / 2D)), y = Math.Max(0D, Math.Min(1D, (top + 1D - bottom) / 2D));
                double reachX = Math.Max(x, 1D - x), reachY = Math.Max(y, 1D - y);
                area.FillRadialGradient = new OfficeRadialGradient(x, y, 0D, x, y, isEllipse ? Math.Max(reachX, reachY) : Math.Sqrt(reachX * reachX + reachY * reachY), radial.Stops);
            }
            var drawing = new OfficeDrawing(width, height);
            drawing.AddShape(area, 0D, 0D);
            OfficeRasterImage image = isRectangular
                ? PaintRectangularGradient(area.FillRadialGradient!.Stops, left, top, right, bottom, Math.Max(1, (int)Math.Round(width * scale)), Math.Max(1, (int)Math.Round(height * scale)))
                : OfficeDrawingRasterRenderer.Render(drawing, scale);
            Approximate("gradients that don't run evenly in one direction, which are saved as pictures");
            AddImage(table, OfficePngWriter.Encode(image), "image/png", OfficeArtPaintWriter.PictureFill, 1D, rotates);

            // The rectangle the gradient starts from, as shares of the shape from each side. Gradients from a corner have it there.
            double Share(string side) => (OfficeDrawingColorTransforms.ParsePercentage(path.Child(A, "fillToRect").Attribute(side)) ?? 0) / 100000D;
        }

        // Rectangles inside each other, from the inner one with the first color to the edges with the last one.
        // As Excel paints them, the colors mix in linear light and change slowly next to each stop.
        private static OfficeRasterImage PaintRectangularGradient(IReadOnlyList<OfficeGradientStop> stops, double left, double top, double right, double bottom, int width, int height) {
            var image = new OfficeRasterImage(width, height);
            double Distance(int place, int length, double before, double after) {
                double position = (place + 0.5D) / length;
                return position < before ? (before - position) / before : position > 1D - after ? (position - 1D + after) / after : 0D;
            }
            for (int y = 0; y < height; y++) {
                for (int x = 0; x < width; x++) {
                    double ratio = Ease(Math.Max(Distance(x, width, left, right), Distance(y, height, top, bottom)));
                    image.SetPixel(x, y, OfficeRasterCanvas.InterpolateGradientStops(stops, ratio, interpolation: OfficeGradientColorInterpolation.LinearRgb));
                }
            }
            return image;

            double Ease(double ratio) {
                for (int index = 1; index < stops.Count; index++) {
                    double start = stops[index - 1].Offset, length = stops[index].Offset - start, share = (ratio - start) / length;
                    if (length > 0D && share is >= 0D and <= 1D) return start + length * share * share * (3D - 2D * share);
                }
                return ratio;
            }
        }

        private static byte[] CreatePatternTile(OfficeShapeFill fill) {
            var tile = new OfficeRasterImage(PatternPixels, PatternPixels);
            for (int y = 0; y < PatternPixels; y++) {
                for (int x = 0; x < PatternPixels; x++) tile.SetPixel(x, y, OfficePresetPatterns.IsForeground(fill.Pattern, x, y) ? OfficeColor.White : OfficeColor.Black);
            }
            // Without a resolution, Excel draws a dot of the tile as a dot of the screen instead of scaling it.
            return OfficePngWriter.Encode(tile, new OfficePngEncodeOptions { WritePhysicalResolution = false });
        }

        private void ReportLostPictureFill(OfficeXmlNode fill) {
            OfficeXmlNode tile = fill.Child(A, "tile");
            if (HasInsets(fill.Child(A, "srcRect")) || HasInsets(fill.Child(A, "stretch").Child(A, "fillRect"))
                || (tile.Attribute("sx") ?? "100000") is not ("100000" or "100%") || (tile.Attribute("sy") ?? "100000") is not ("100000" or "100%")
                || (tile.Attribute("tx") ?? "0") != "0" || (tile.Attribute("ty") ?? "0") != "0" || (tile.Attribute("flip") ?? "none") != "none"
                || fill.Child(A, "blip").Children().ToList().Any(static effect => effect.LocalName is not ("extLst" or "alphaModFix"))) {
                Approximate("crops, offsets and color changes of pictures that fill a shape");
            }

            static bool HasInsets(OfficeXmlNode rectangle) => new[] { "l", "t", "r", "b" }.Any(side => (rectangle.Attribute(side) ?? "0") is not ("0" or "0%"));
        }

        private void AddLine(OfficeArtPropertyTableWriter table, OfficeXmlNode properties) {
            ExcelDrawingOutline outline = ExcelDrawingShapeReader.ReadOutline(properties, _workbookPart);
            OfficeXmlNode line = properties.Child(A, "ln");
            OfficeColor? color = outline.Color;
            if (outline.Kind == ExcelDrawingPaintKind.Unsupported) {
                OfficeXmlNode paint = line.Child(A, "gradFill").Child(A, "gsLst").Child(A, "gs");
                if (paint.IsNone) paint = line.Child(A, "pattFill").Child(A, "fgClr");
                color = ExcelDrawingShapeReader.ResolveColor(paint, _workbookPart);
                if (paint.Exists) Approximate("gradients and patterns of lines, which become one color");
                else if (line.Child(A, "solidFill").Exists || outline.FromStyle) Approximate("lines with colors that can't be found in the workbook theme");
            }
            // What the line doesn't set itself comes from the line style of the theme.
            OfficeXmlNode style = ExcelDrawingShapeReader.GetStyleLine(properties, _workbookPart);
            bool hasPaint = line.Child(A, "solidFill").Exists || line.Child(A, "gradFill").Exists || line.Child(A, "pattFill").Exists;
            if (color is not OfficeColor visible || outline.Kind == ExcelDrawingPaintKind.None || !hasPaint && style.Child(A, "noFill").Exists) {
                OfficeArtPaintWriter.AddNoLine(table);
                return;
            }
            if (line.Child(A, "custDash").Exists) Approximate("custom dashes of lines");
            string? Join(OfficeXmlNode source) => source.Children().ToList().Select(static child => child.LocalName).FirstOrDefault(static name => name is "round" or "bevel" or "miter");
            bool hasDash = line.Child(A, "prstDash").Exists || line.Child(A, "custDash").Exists;
            if (!hasDash && style.Child(A, "custDash").Exists) Approximate("custom dashes of lines");
            OfficeArtPaintWriter.AddLine(table, visible, line.Int64Attribute("w") ?? style.Int64Attribute("w") ?? DefaultLineWidth,
                line.Attribute("cmpd") ?? style.Attribute("cmpd"), (hasDash ? line : style).Child(A, "prstDash").Attribute("val"), line.Attribute("cap") ?? style.Attribute("cap"),
                Join(line) ?? Join(style), ReadEnd("headEnd"), ReadEnd("tailEnd"));

            OfficeArtLineEnd ReadEnd(string name) {
                OfficeXmlNode end = line.Child(A, name);
                if (end.IsNone) end = style.Child(A, name);
                return new OfficeArtLineEnd(end.Attribute("type"), end.Attribute("w"), end.Attribute("len"));
            }
        }

        private const long DefaultLineWidth = 9525L;

        private void AddEffects(OfficeArtPropertyTableWriter table, OfficeXmlNode element, OfficeXmlNode properties, OfficeXmlNode transform) {
            OfficeXmlNode effects = properties.Child(A, "effectLst"), shadow = effects.Child(A, "outerShdw");
            bool loses = effects.Children().ToList().Any(static effect => effect.LocalName != "outerShdw") || HasContent(properties.Child(A, "effectDag"))
                || effects.IsNone && IsThemeFormatted(properties, "effectRef", "effectStyleLst", static style => HasContent(style.Child(A, "effectLst")) || style.Child(A, "sp3d").Exists);
            if (properties.Child(A, "sp3d") is { Exists: true } solid && (HasContent(solid) || solid.HasAttributes)
                || (properties.Child(A, "scene3d").Child(A, "camera").Attribute("prst") ?? "orthographicFront") != "orthographicFront") loses = true;
            if (loses) Approximate("glows, reflections, soft edges, 3-D and theme effects of shapes");
            if (shadow.IsNone) return;
            if (ExcelDrawingShapeReader.ResolveColor(shadow, _workbookPart) is not { } color) {
                Approximate("shadows with colors that can't be found in the workbook theme");
                return;
            }
            if (color.A == 0) return;
            double Share(string name) => (OfficeDrawingColorTransforms.ParsePercentage(shadow.Attribute(name)) ?? 100000) / 100000D;
            if (Math.Abs(Share("sx") - 1D) > 0.25D || Math.Abs(Share("sy") - 1D) > 0.25D || (shadow.Int32Attribute("kx") ?? 0) != 0 || (shadow.Int32Attribute("ky") ?? 0) != 0) {
                Approximate("shadows in perspective");
                return;
            }
            if (Share("sx") != 1D || Share("sy") != 1D) Approximate("shadows larger or smaller than their shape");
            double distance = shadow.Int64Attribute("dist") ?? 0L, direction = (shadow.Int32Attribute("dir") ?? 0) / 60000D * Math.PI / 180D;
            // The format keeps the direction on the sheet, whichever way the shape is turned.
            if (shadow.BooleanAttribute("rotWithShape") != false) direction += (transform.Int64Attribute("rot") ?? 0L) / 60000D * Math.PI / 180D;
            OfficeArtPaintWriter.AddShadow(table, color, Math.Cos(direction) * distance, Math.Sin(direction) * distance, shadow.Int64Attribute("blurRad") ?? 0L);
        }

        // Whether the shape style points to a theme format with content this writer doesn't follow.
        private bool IsThemeFormatted(OfficeXmlNode properties, string reference, string list, Func<OfficeXmlNode, bool> isLost) {
            int index = properties.Parent.Child(Xdr, "style").Child(A, reference).Int32Attribute("idx") ?? 0;
            if (index is < 1 or > 1000) return false;
            OfficeXmlNode format = _workbookPart.Theme.Root.Child(A, "themeElements").Child(A, "fmtScheme").Child(A, list).Children().ToList().ElementAtOrDefault(index - 1);
            return format.Exists && isLost(format);
        }
    }
}
