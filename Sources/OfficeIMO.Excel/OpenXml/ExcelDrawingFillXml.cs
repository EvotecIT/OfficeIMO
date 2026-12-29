using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>
    /// Writes and reads the DrawingML fill choices (<c>a:noFill</c>, <c>a:solidFill</c>, <c>a:gradFill</c>,
    /// <c>a:pattFill</c>, <c>a:blipFill</c>) of worksheet shapes as the shared <see cref="OfficeShapeFill"/>.
    /// </summary>
    internal static class ExcelDrawingFillXml {
        internal const int MaximumGradientStops = 64;

        /// <summary>Builds the fill element for <paramref name="fill"/>, or <c>a:noFill</c> when it is null.</summary>
        /// <param name="context">Any element of the drawing part, used to create the new elements.</param>
        /// <param name="fill">The fill to write.</param>
        /// <param name="theme">Supplies the status colors, which have no native theme slot.</param>
        /// <param name="createBlip">Stores a picture fill's image and returns the <c>a:blip</c> made for the given <c>a:blipFill</c>.</param>
        internal static OfficeXmlNode Create(OfficeXmlNode context, OfficeShapeFill? fill, OfficeTheme theme,
            Func<OfficeXmlNode, byte[], string?, OfficeXmlNode> createBlip) {
            if (fill == null) return context.New(A, "noFill");
            switch (fill.Kind) {
                case OfficeShapeFillKind.None:
                    return context.New(A, "noFill");
                case OfficeShapeFillKind.Solid:
                    return ExcelDrawingShapeWriter.NewSolidFill(context, fill.Color, theme);
                case OfficeShapeFillKind.LinearGradient:
                case OfficeShapeFillKind.PathGradient:
                    return CreateGradient(context, fill, theme);
                case OfficeShapeFillKind.Pattern:
                    OfficeXmlNode pattern = context.New(A, "pattFill").Attr("prst", fill.Pattern.ToOpenXmlToken());
                    return pattern.With(
                        pattern.New(A, "fgClr").With(NewColor(pattern, fill.Color, theme)),
                        pattern.New(A, "bgClr").With(NewColor(pattern, fill.BackgroundColor, theme)));
                case OfficeShapeFillKind.Picture:
                    byte[]? bytes = fill.ImageBytes;
                    if (bytes == null) throw new ArgumentException("The picture fill has no image bytes to store.", nameof(fill));
                    OfficeXmlNode blipFill = context.New(A, "blipFill");
                    OfficeXmlNode blip = createBlip(blipFill, bytes, fill.ImageContentType);
                    if (fill.Opacity is double opacity) {
                        blip.Append(blip.New(A, "alphaModFix").Attr("amt", ((int)Math.Round(opacity * 100000D)).ToString(CultureInfo.InvariantCulture)));
                    }
                    if (fill.Tile) return blipFill.With(blip, blipFill.New(A, "tile"));
                    OfficeXmlNode stretch = blipFill.New(A, "stretch");
                    return blipFill.With(blip, stretch.With(stretch.New(A, "fillRect")));
                default:
                    throw new ArgumentOutOfRangeException(nameof(fill));
            }
        }

        private static OfficeXmlNode CreateGradient(OfficeXmlNode context, OfficeShapeFill fill, OfficeTheme theme) {
            if (fill.GradientStops.Count > MaximumGradientStops) {
                throw new ArgumentException("A gradient can have at most " + MaximumGradientStops + " stops.", nameof(fill));
            }
            OfficeXmlNode gradient = context.New(A, "gradFill").Attr("flip", "none").Attr("rotWithShape", fill.RotateWithShape ? "1" : "0");
            OfficeXmlNode stops = gradient.New(A, "gsLst");
            foreach (OfficeGradientStop stop in fill.GradientStops) {
                OfficeXmlNode element = stops.New(A, "gs").Attr("pos", ((int)Math.Round(stop.Offset * 100000D)).ToString(CultureInfo.InvariantCulture));
                stops.Append(element.With(NewColor(element, stop.Color, theme)));
            }
            gradient.Append(stops);
            if (fill.Kind == OfficeShapeFillKind.LinearGradient) {
                gradient.Append(gradient.New(A, "lin")
                    .Attr("ang", ((int)Math.Round(fill.GradientAngleDegrees * 60000D) % 21600000).ToString(CultureInfo.InvariantCulture))
                    .Attr("scaled", "0"));
            } else {
                OfficeXmlNode path = gradient.New(A, "path").Attr("path", fill.GradientPath switch {
                    OfficeGradientPathShape.Rectangle => "rect",
                    OfficeGradientPathShape.Shape => "shape",
                    _ => "circle"
                });
                path.Append(path.New(A, "fillToRect").Attr("l", "50000").Attr("t", "50000").Attr("r", "50000").Attr("b", "50000"));
                gradient.Append(path);
            }
            gradient.Append(gradient.New(A, "tileRect"));
            return gradient;
        }

        /// <summary>A color with a theme slot stays linked to the workbook theme; a status color is written as a literal.</summary>
        internal static OfficeXmlNode NewColor(OfficeXmlNode context, OfficeColor color, OfficeTheme theme) {
            if (color.ThemeSlot is string slot) return context.New(A, "schemeClr").Attr("val", slot);
            color = color.Resolve(theme);
            OfficeXmlNode rgb = context.New(A, "srgbClr").Attr("val", color.ToRgbHex());
            if (color.A < 255) rgb.Append(rgb.NewVal(A, "alpha", (int)Math.Round(color.A * 100000D / 255D)));
            return rgb;
        }

        /// <summary>
        /// Reads a gradient, pattern or picture fill element. Returns null when the element is none of them, or when a
        /// color it needs cannot be resolved.
        /// </summary>
        /// <param name="fill">The <c>a:gradFill</c>, <c>a:pattFill</c> or <c>a:blipFill</c> element.</param>
        /// <param name="resolveColor">Resolves a color container against the workbook theme.</param>
        /// <param name="drawingPart">The drawing part that owns a picture fill's image relationship.</param>
        internal static OfficeShapeFill? ReadNonSolid(OfficeXmlNode fill, Func<OfficeXmlNode, OfficeColor?> resolveColor, ExcelPartRef drawingPart) {
            if (fill.Is(A, "gradFill")) {
                var stops = new List<OfficeGradientStop>();
                foreach (OfficeXmlNode stop in fill.Child(A, "gsLst").Children(A, "gs")) {
                    if (stops.Count == MaximumGradientStops) break;
                    OfficeColor? color = resolveColor(stop);
                    if (!color.HasValue) return null;
                    double position = Math.Max(0D, Math.Min(1D, (OfficeDrawingColorTransforms.ParsePercentage(stop.Attribute("pos")) ?? 0) / 100000D));
                    stops.Add(new OfficeGradientStop(position, color.Value));
                }
                if (stops.Count < 2) return stops.Count == 1 ? OfficeShapeFill.Solid(stops[0].Color) : null;
                bool rotateWithShape = fill.Attribute("rotWithShape") is not ("0" or "false");
                OfficeXmlNode path = fill.Child(A, "path");
                if (path.Exists) {
                    OfficeGradientPathShape shape = path.Attribute("path") switch {
                        "rect" => OfficeGradientPathShape.Rectangle,
                        "shape" => OfficeGradientPathShape.Shape,
                        _ => OfficeGradientPathShape.Circle
                    };
                    return OfficeShapeFill.PathGradient(shape, stops, rotateWithShape);
                }
                // A gradient without a direction runs left to right.
                return OfficeShapeFill.LinearGradient((fill.Child(A, "lin").Int32Attribute("ang") ?? 0) / 60000D, stops, rotateWithShape);
            }

            if (fill.Is(A, "pattFill")) {
                OfficeColor foreground = resolveColor(fill.Child(A, "fgClr")) ?? OfficeColor.Black;
                OfficeColor background = resolveColor(fill.Child(A, "bgClr")) ?? OfficeColor.White;
                OfficePresetPatternType pattern = ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(fill.Attribute("prst") ?? string.Empty,
                    out OfficePresetPatternType parsed) ? parsed : OfficePresetPatternType.Percent5;
                return OfficeShapeFill.Patterned(pattern, foreground, background);
            }

            if (fill.Is(A, "blipFill") || fill.Is(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetDrawing, "blipFill")) {
                var (image, tile, opacity) = PictureSource(fill, drawingPart);
                if (image.IsNone) return OfficeShapeFill.PictureFromDocument(null, null, tile, opacity);
                using Stream source = image.OpenRead();
                using var buffer = new MemoryStream();
                source.CopyTo(buffer);
                return OfficeShapeFill.PictureFromDocument(buffer.ToArray(), image.ContentType, tile, opacity);
            }

            return null;
        }

        internal static (ExcelPartRef Image, bool Tile, double? Opacity) PictureSource(OfficeXmlNode fill, ExcelPartRef drawingPart) {
            OfficeXmlNode blip = fill.Child(A, "blip");
            bool tile = fill.Child(A, "tile").Exists;
            double? opacity = OfficeDrawingColorTransforms.ParsePercentage(blip.Child(A, "alphaModFix").Attribute("amt")) is int amount
                ? Math.Max(0D, Math.Min(1D, amount / 100000D)) : null;
            ExcelPartRef image = drawingPart.GetPartById(blip.RelationshipAttribute("embed"));
            return (image, tile, opacity);
        }
    }
}
