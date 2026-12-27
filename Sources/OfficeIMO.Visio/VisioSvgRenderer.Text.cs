using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;


namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        private static void WriteShapeText(XmlWriter writer, VisioPage page, VisioShape shape, VisioRenderProjection projection, VisioSvgRenderSettings options, VisioNativeTextStyleResolver textStyles, VisioNativeShapeTransform transform) {
            VisioTextStyle? style = VisioTextBackground.Effective(shape);
            VisioTextFramePlacement frame = VisioTextFramePlacement.Resolve(shape, projection.DrawingToPhysical, transform);
            (double x, double y) = ToSvg(page, frame.PageX, frame.PageY, projection);
            WriteText(
                writer,
                shape.Text!,
                x,
                y,
                style,
                defaultSize: 10D,
                scale: projection.PhysicalDensity,
                rotateRadians: frame.Angle,
                maxWidth: Math.Max(12D, frame.ContentWidth * projection.GeometryDensity),
                maxHeight: Math.Max(8D, frame.ContentHeight * projection.GeometryDensity),
                richText: VisioRichTextProjection.Create(page, shape, projection.PhysicalDensity, options.CancellationToken, textStyles),
                cancellationToken: options.CancellationToken);
        }

        private static bool HasVisibleLine(VisioShape shape) =>
            shape.LinePattern != 0 && shape.LineWeight > 0D && shape.LineColor.A > 0;
        private static void WriteText(
            XmlWriter writer,
            string text,
            double x,
            double y,
            VisioTextStyle? style,
            double defaultSize,
            double scale,
            double rotateRadians,
            double maxWidth = 0D,
            double maxHeight = 0D,
            bool connectorLabel = false,
            bool labelAdjusted = false,
            VisioRichTextProjection? richText = null,
            System.Threading.CancellationToken cancellationToken = default) {
            if (richText != null) {
                WriteRichText(writer, richText, x, y, style, rotateRadians, maxWidth, maxHeight,
                    connectorLabel, labelAdjusted, cancellationToken);
                return;
            }
            text = ResolveSvgDisplayText(text, style);
            double fontSize = PointsToSvgPixels(style?.FontSizePoints ?? defaultSize, scale);
            string fontFamily = ResolveSvgTextFontFamily(style);
            OfficeFontStyle fontStyle = ResolveOfficeFontStyle(style);
            OfficeTextMeasurer textMeasurer = OfficeTextMeasurer.Create(new OfficeFontInfo(fontFamily, fontSize, fontStyle));
            double availableWidth = IsFinitePositive(maxWidth) ? maxWidth : double.PositiveInfinity;
            double availableHeight = IsFinitePositive(maxHeight) ? maxHeight : double.PositiveInfinity;
            OfficeAlignment alignment = VisioDrawingTextAlignment.ToOfficeAlignment(style?.HorizontalAlignment);
            OfficeTextVerticalAlignment verticalAlignment = VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment);
            OfficeTextBaseline baseline = style?.Baseline ?? OfficeTextBaseline.Normal;
            double baselineScale = baseline == OfficeTextBaseline.Normal ? 1D : 0.65D;
            OfficeTextBlockRenderPlan plan = VisioRichTextLayout.CreatePlan(
                text,
                fontSize,
                x,
                y,
                availableWidth,
                availableHeight,
                (candidate, candidateFontSize) => MeasureSvgTextWidth(textMeasurer, candidate, candidateFontSize * baselineScale, fontFamily, fontStyle),
                alignment,
                verticalAlignment,
                lineHeightFactor: 1.2D * baselineScale);
            double renderedFontSize = fontSize * baselineScale;

            Color? backgroundColor = ResolveTextBackground(style);
            double padX = Math.Max(3D, renderedFontSize * 0.22D);
            double padY = Math.Max(2D, renderedFontSize * 0.16D);
            OfficeTextBlockRenderer.WriteSvgTextBox(
                writer,
                plan,
                style?.Color ?? Color.FromRgb(17, 24, 39),
                fontFamily,
                style?.Bold == true,
                style?.Italic == true,
                style?.Underline == true,
                RadiansToDegrees(-rotateRadians),
                x,
                y,
                SvgNamespace,
                backgroundColor,
                padX,
                padY,
                textWriter => ConfigureSvgTextAttributes(textWriter, style, labelAdjusted),
                backgroundWriter => ConfigureTextBackgroundAttributes(backgroundWriter, connectorLabel, labelAdjusted),
                strikethrough: style?.Strikethrough == true,
                underlineStyle: style?.UnderlineStyle ?? OfficeTextDecorationStyle.None,
                strikethroughStyle: style?.StrikethroughStyle ?? OfficeTextDecorationStyle.None,
                baseline: baseline);
        }

        private static void WriteArrow(XmlWriter writer, VisioArrowOutline arrow, Color color, VisioRenderProjection projection,
            Func<(double X, double Y), OfficePoint> map) {
            writer.WriteStartElement("path", SvgNamespace);
            writer.WriteAttributeString("data-officeimo-connector-arrow", arrow.AtStart ? "start" : "end");
            writer.WriteAttributeString("d", FormatPath(arrow.Path, map));
            if (arrow.Filled) OfficeSvgFormatting.WriteColorAttribute(writer, "fill", color);
            else writer.WriteAttributeString("fill", "none");
            if (arrow.Filled) writer.WriteAttributeString("stroke", "none");
            else {
                OfficeSvgFormatting.WriteColorAttribute(writer, "stroke", color);
                writer.WriteNumberAttribute("stroke-width", Math.Max(arrow.StrokeWidth * projection.GeometryDensity, VisioLineRendering.HairlineWidth));
                writer.WriteStrokeLineCapAttribute(OfficeStrokeLineCap.Round);
                writer.WriteStrokeLineJoinAttribute(OfficeStrokeLineJoin.Round);
            }
            writer.WriteEndElement();
        }

        private static void WriteDashes(XmlWriter writer, int linePattern, double strokeWidth, bool roundCaps) {
            if (VisioLineRendering.GetDashes(linePattern, strokeWidth, roundCaps) is { } dashes)
                writer.WriteStrokeDashArrayAttribute(string.Join(" ", dashes.Select(Format)));
        }

        private static double MeasureSvgTextWidth(OfficeTextMeasurer measurer, string? text, double fontSize, string fontFamily, OfficeFontStyle fontStyle) =>
            measurer.MeasureWidth(text, measurer.CreateStyle(new OfficeFontInfo(fontFamily, fontSize, fontStyle), dpi: 72D));

        private static string ResolveSvgTextFontFamily(VisioTextStyle? style) =>
            string.IsNullOrWhiteSpace(style?.FontFamily) ? "Aptos, Calibri, Arial, sans-serif" : style!.FontFamily!;

        private static OfficeFontStyle ResolveOfficeFontStyle(VisioTextStyle? style) {
            OfficeFontStyle fontStyle = OfficeFontStyle.Regular;
            if (style?.Bold == true) {
                fontStyle |= OfficeFontStyle.Bold;
            }

            if (style?.Italic == true) {
                fontStyle |= OfficeFontStyle.Italic;
            }

            if (style?.Underline == true) {
                fontStyle |= OfficeFontStyle.Underline;
            }

            if (style?.Strikethrough == true) {
                fontStyle |= OfficeFontStyle.Strikethrough;
            }

            return fontStyle;
        }

        private static bool IsFinitePositive(double value) =>
            value > 0D && !double.IsNaN(value) && !double.IsInfinity(value);

        // Text has a background only when the file states one, as in Visio.
        private static Color? ResolveTextBackground(VisioTextStyle? style) =>
            style?.BackgroundColor is Color background ? ApplyBackgroundTransparency(background, style.BackgroundTransparency) : null;

        private static string ResolveSvgDisplayText(string text, VisioTextStyle? style) => style?.Capitalization switch {
            VisioTextCapitalization.AllCaps => OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Uppercase, CultureInfo.InvariantCulture),
            VisioTextCapitalization.InitialCaps => OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Capitalize, CultureInfo.InvariantCulture),
            _ => text
        };

        private static void ConfigureSvgTextAttributes(XmlWriter writer, VisioTextStyle? style, bool labelAdjusted) {
            if (labelAdjusted) writer.WriteAttributeString("data-officeimo-label-adjusted", "true");
            if (style?.SmallCaps == true) writer.WriteAttributeString("font-variant", "small-caps");
        }

        private static Color ApplyBackgroundTransparency(Color color, double? transparency) {
            if (!transparency.HasValue) {
                return color;
            }

            double clamped = Math.Max(0D, Math.Min(100D, transparency.Value));
            byte alpha = (byte)Math.Round(color.A * (1D - (clamped / 100D)));
            return Color.FromRgba(color.R, color.G, color.B, alpha);
        }

        private static void ConfigureTextBackgroundAttributes(XmlWriter writer, bool connectorLabel, bool labelAdjusted) {
            writer.WriteAttributeString("data-officeimo-text-background", "true");
            if (connectorLabel) {
                writer.WriteAttributeString("data-officeimo-connector-label-background", "true");
            }

            if (labelAdjusted) {
                writer.WriteAttributeString("data-officeimo-label-adjusted", "true");
            }
        }

        private static string FormatTextRotation(double radians, double centerX, double centerY) =>
            OfficeSvgFormatting.FormatRotateTransform(RadiansToDegrees(-radians), centerX, centerY);

    }
}
