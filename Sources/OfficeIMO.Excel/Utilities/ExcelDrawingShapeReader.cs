using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>How a worksheet shape's fill or outline is painted.</summary>
    internal enum ExcelDrawingPaintKind {
        /// <summary>Not painted: <c>a:noFill</c>, or nothing authored and no style reference.</summary>
        None,
        /// <summary>One resolved color, from a direct solid fill or the shape style.</summary>
        Solid,
        /// <summary>A fill the typed model does not describe, such as a gradient, pattern or picture.</summary>
        Unsupported
    }

    /// <summary>A shape outline as authored: paint, color, width and dash.</summary>
    internal readonly struct ExcelDrawingOutline {
        internal ExcelDrawingOutline(ExcelDrawingPaintKind kind, OfficeColor? color, long? widthEmu, OfficeStrokeDashStyle dashStyle,
            OfficeStrokeLineCap? lineCap, OfficeStrokeLineJoin? lineJoin, bool fromStyle) {
            Kind = kind;
            Color = color;
            WidthEmu = widthEmu;
            DashStyle = dashStyle;
            LineCap = lineCap;
            LineJoin = lineJoin;
            FromStyle = fromStyle;
        }

        internal ExcelDrawingPaintKind Kind { get; }
        internal OfficeColor? Color { get; }
        /// <summary>The authored <c>w</c>, or null when the outline leaves it to the default.</summary>
        internal long? WidthEmu { get; }
        internal OfficeStrokeDashStyle DashStyle { get; }
        internal OfficeStrokeLineCap? LineCap { get; }
        internal OfficeStrokeLineJoin? LineJoin { get; }
        /// <summary>Whether the outline comes from the shape style's line reference rather than <c>a:ln</c>.</summary>
        internal bool FromStyle { get; }
    }

    /// <summary>
    /// Reads worksheet shape markup (<c>xdr:sp</c>) once for every consumer: the typed <see cref="ExcelShape"/> model
    /// and the image and PDF exporters' drawing-object resolver.
    /// </summary>
    internal static class ExcelDrawingShapeReader {
        private const int A = OfficeXmlNamespaces.DrawingML;
        private const int Xdr = OfficeXmlNamespaces.SpreadsheetDrawing;

        /// <summary>Resolves a DrawingML color container, applying the workbook theme for scheme colors.</summary>
        internal static OfficeColor? ResolveColor(OfficeXmlNode color, ExcelPartRef workbookPart) =>
            color.IsNone ? null
                : OfficeOpenXmlThemeColorResolver.ResolveColor(color, ExcelThemeColorResolver.FindColorScheme(workbookPart.Theme.Root));

        /// <summary>The scheme color of the shape style's fill or line reference, or none.</summary>
        internal static OfficeXmlNode GetStyleColor(OfficeXmlNode shapeProperties, string referenceName) =>
            shapeProperties.Parent.Child(Xdr, "style").Child(A, referenceName).Child(A, "schemeClr");

        internal static ExcelDrawingPaintKind ReadFill(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart, out OfficeColor? color) {
            color = null;
            if (shapeProperties.IsNone || shapeProperties.Child(A, "noFill").Exists) return ExcelDrawingPaintKind.None;
            OfficeXmlNode solidFill = shapeProperties.Child(A, "solidFill");
            if (solidFill.IsNone) solidFill = GetStyleColor(shapeProperties, "fillRef");
            if (solidFill.IsNone) {
                return HasOtherFill(shapeProperties) || GetStyleReference(shapeProperties, "fillRef").Exists
                    ? ExcelDrawingPaintKind.Unsupported
                    : ExcelDrawingPaintKind.None;
            }

            color = ResolveColor(solidFill, workbookPart);
            return color.HasValue ? ExcelDrawingPaintKind.Solid : ExcelDrawingPaintKind.Unsupported;
        }

        internal static ExcelDrawingOutline ReadOutline(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart) {
            OfficeXmlNode outline = shapeProperties.Child(A, "ln");
            if (outline.IsNone) {
                OfficeXmlNode styleLineFill = GetStyleColor(shapeProperties, "lnRef");
                if (styleLineFill.IsNone) {
                    return new ExcelDrawingOutline(ExcelDrawingPaintKind.None, null, null, OfficeStrokeDashStyle.Solid, null, null, fromStyle: false);
                }

                OfficeColor? styleColor = ResolveColor(styleLineFill, workbookPart);
                return new ExcelDrawingOutline(styleColor.HasValue ? ExcelDrawingPaintKind.Solid : ExcelDrawingPaintKind.Unsupported,
                    styleColor, null, OfficeStrokeDashStyle.Solid, null, null, fromStyle: true);
            }

            long? width = outline.Int64Attribute("w") is long w && w > 0 ? w : null;
            OfficeStrokeDashStyle dash = ResolveDashStyle(outline);
            OfficeStrokeLineCap? cap = ResolveLineCap(outline.Attribute("cap"));
            OfficeStrokeLineJoin? join = ResolveLineJoin(outline);
            if (outline.Child(A, "noFill").Exists) {
                return new ExcelDrawingOutline(ExcelDrawingPaintKind.None, null, width, dash, cap, join, fromStyle: false);
            }

            OfficeXmlNode solidFill = outline.Child(A, "solidFill");
            OfficeColor? color = solidFill.IsNone ? null : ResolveColor(solidFill, workbookPart);
            return new ExcelDrawingOutline(color.HasValue ? ExcelDrawingPaintKind.Solid : ExcelDrawingPaintKind.Unsupported,
                color, width, dash, cap, join, fromStyle: false);
        }

        internal static OfficeStrokeDashStyle ResolveDashStyle(OfficeXmlNode outline) {
            switch (outline.Child(A, "prstDash").Attribute("val")) {
                case "dash":
                case "lgDash":
                case "sysDash":
                    return OfficeStrokeDashStyle.Dash;
                case "dot":
                case "sysDot":
                    return OfficeStrokeDashStyle.Dot;
                case "dashDot":
                case "lgDashDot":
                case "sysDashDot":
                    return OfficeStrokeDashStyle.DashDot;
                case "lgDashDotDot":
                case "sysDashDotDot":
                    return OfficeStrokeDashStyle.DashDotDot;
                default:
                    return OfficeStrokeDashStyle.Solid;
            }
        }

        private static OfficeStrokeLineCap? ResolveLineCap(string? cap) => cap switch {
            "rnd" => OfficeStrokeLineCap.Round,
            "sq" => OfficeStrokeLineCap.Square,
            "flat" => OfficeStrokeLineCap.Butt,
            _ => null
        };

        private static OfficeStrokeLineJoin? ResolveLineJoin(OfficeXmlNode outline) {
            foreach (OfficeXmlNode child in outline.Children()) {
                switch (child.LocalName) {
                    case "round": return OfficeStrokeLineJoin.Round;
                    case "bevel": return OfficeStrokeLineJoin.Bevel;
                    case "miter": return OfficeStrokeLineJoin.Miter;
                }
            }
            return null;
        }

        /// <summary>The first paragraph alignment the text body sets; DrawingML paragraphs default to left.</summary>
        internal static OfficeTextAlignment? ReadTextAlignment(OfficeXmlNode textBody) {
            foreach (OfficeXmlNode paragraph in textBody.Children(A, "p")) {
                switch (paragraph.Child(A, "pPr").Attribute("algn")) {
                    case "l": return OfficeTextAlignment.Left;
                    case "ctr": return OfficeTextAlignment.Center;
                    case "r": return OfficeTextAlignment.Right;
                    case "just":
                    case "dist":
                    case "justLow":
                    case "thaiDist":
                        return OfficeTextAlignment.Justify;
                }
            }
            return null;
        }

        /// <summary>The body's vertical anchor, or null when it is not authored (DrawingML then anchors at the top).</summary>
        internal static OfficeTextVerticalAlignment? ReadVerticalAlignment(OfficeXmlNode bodyProperties) => bodyProperties.Attribute("anchor") switch {
            "t" => OfficeTextVerticalAlignment.Top,
            "ctr" => OfficeTextVerticalAlignment.Center,
            "b" => OfficeTextVerticalAlignment.Bottom,
            _ => null
        };

        /// <summary>The paragraph's text, with line breaks as <paramref name="lineBreak"/>.</summary>
        internal static string GetParagraphText(OfficeXmlNode paragraph, string lineBreak) {
            var builder = new System.Text.StringBuilder();
            AppendText(paragraph, builder, lineBreak);
            return builder.ToString();
        }

        private static void AppendText(OfficeXmlNode element, System.Text.StringBuilder builder, string lineBreak) {
            if (element.Is(A, "t")) {
                builder.Append(element.InnerText);
                return;
            }

            if (element.Is(A, "br")) {
                builder.Append(lineBreak);
                return;
            }

            foreach (OfficeXmlNode child in element.Children()) {
                AppendText(child, builder, lineBreak);
            }
        }

        /// <summary>
        /// Reads the text runs of a shape. Paragraphs and line breaks become <c>\n</c> at the end of the run before them,
        /// so joining the run texts gives the shape text.
        /// </summary>
        internal static List<ExcelRichTextRun> ReadRuns(OfficeXmlNode textBody, ExcelPartRef workbookPart) {
            var runs = new List<ExcelRichTextRun>();
            bool first = true;
            foreach (OfficeXmlNode paragraph in textBody.Children(A, "p")) {
                if (!first) AppendBreak(runs);
                first = false;
                foreach (OfficeXmlNode child in paragraph.Children()) {
                    if (child.Is(A, "br")) {
                        AppendBreak(runs);
                    } else if (child.Is(A, "r") || child.Is(A, "fld")) {
                        runs.Add(ReadRun(child.Child(A, "rPr"), child.ChildText(A, "t") ?? string.Empty, workbookPart));
                    }
                }
            }
            return runs;
        }

        private static void AppendBreak(List<ExcelRichTextRun> runs) {
            if (runs.Count == 0) runs.Add(new ExcelRichTextRun("\n"));
            else runs[runs.Count - 1].Text += "\n";
        }

        /// <summary>Reads DrawingML run properties into a run; only authored Boolean properties are set.</summary>
        internal static ExcelRichTextRun ReadRun(OfficeXmlNode runProperties, string text, ExcelPartRef workbookPart) {
            var run = new ExcelRichTextRun(text);
            if (runProperties.IsNone) return run;
            run.Color = ResolveColor(runProperties.Child(A, "solidFill"), workbookPart);
            run.FontFamily = ResolveThemeFontFamily(NormalizeFontFamily(runProperties.Child(A, "latin").Attribute("typeface")), workbookPart);
            if (int.TryParse(runProperties.Attribute("sz"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int size) && size > 0) {
                run.FontSize = OfficeLength.Points(size / 100D);
            }
            if (runProperties.Attribute("b") is string bold) run.Bold = IsTrue(bold);
            if (runProperties.Attribute("i") is string italic) run.Italic = IsTrue(italic);
            if (runProperties.Attribute("u") is string underline) run.Underline = !string.Equals(underline, "none", StringComparison.OrdinalIgnoreCase);
            if (runProperties.Attribute("strike") is string strike) run.Strikethrough = !string.Equals(strike, "noStrike", StringComparison.OrdinalIgnoreCase);
            return run;
        }

        /// <summary>Replaces a theme reference such as +mj-lt with the family the workbook theme names.</summary>
        private static string? ResolveThemeFontFamily(string? family, ExcelPartRef workbookPart) {
            if (family == null || !family.StartsWith("+", StringComparison.Ordinal)) return family;
            OfficeXmlNode fonts = workbookPart.Theme.Root.Child(A, "themeElements").Child(A, "fontScheme");
            OfficeXmlNode collection = family.StartsWith("+mj-", StringComparison.OrdinalIgnoreCase) ? fonts.Child(A, "majorFont")
                : family.StartsWith("+mn-", StringComparison.OrdinalIgnoreCase) ? fonts.Child(A, "minorFont") : default;
            return NormalizeFontFamily(collection.Child(A, "latin").Attribute("typeface"));
        }

        private static string? NormalizeFontFamily(string? value) =>
            string.IsNullOrWhiteSpace(value) ? null : value!.Trim();

        private static bool IsTrue(string value) =>
            value == "1" || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) || string.Equals(value, "on", StringComparison.OrdinalIgnoreCase);

        private static OfficeXmlNode GetStyleReference(OfficeXmlNode shapeProperties, string referenceName) =>
            shapeProperties.Parent.Child(Xdr, "style").Child(A, referenceName);

        private static bool HasOtherFill(OfficeXmlNode shapeProperties) =>
            shapeProperties.Child(A, "gradFill").Exists || shapeProperties.Child(A, "pattFill").Exists
            || shapeProperties.Child(A, "blipFill").Exists || shapeProperties.Child(A, "grpFill").Exists;
    }
}
