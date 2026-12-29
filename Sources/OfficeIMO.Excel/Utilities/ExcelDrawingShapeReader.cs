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
            OfficeStrokeLineCap? lineCap, OfficeStrokeLineJoin? lineJoin, bool fromStyle,
            OfficeLineMarkerKind startArrow = OfficeLineMarkerKind.None, OfficeLineMarkerKind endArrow = OfficeLineMarkerKind.None) {
            StartArrow = startArrow;
            EndArrow = endArrow;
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
        /// <summary>The arrowhead at the start of the line (<c>a:headEnd</c>).</summary>
        internal OfficeLineMarkerKind StartArrow { get; }
        /// <summary>The arrowhead at the end of the line (<c>a:tailEnd</c>).</summary>
        internal OfficeLineMarkerKind EndArrow { get; }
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

        /// <summary>
        /// Reads the fill of shape or group properties: a direct fill choice, a group fill taken from the enclosing
        /// group, or the shape style's fill reference. Null when the drawing is unfilled; <paramref name="unresolved"/>
        /// is set instead when it is filled with a color this reader cannot resolve.
        /// </summary>
        internal static OfficeShapeFill? ReadFill(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart, ExcelPartRef drawingPart, out bool unresolved) =>
            ReadFill(shapeProperties, workbookPart, drawingPart, out unresolved, out _, deferPictures: false);

        internal static OfficeShapeFill? ReadFill(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart, ExcelPartRef drawingPart,
            out bool unresolved, out OfficeXmlNode picture, bool deferPictures) {
            picture = default;
            unresolved = false;
            if (shapeProperties.IsNone) return null;
            foreach (OfficeXmlNode child in shapeProperties.Children()) {
                if (child.NamespaceId != A) continue;
                switch (child.LocalName) {
                    case "noFill":
                        return null;
                    case "solidFill":
                        OfficeColor? color = ResolveColor(child, workbookPart);
                        unresolved = !color.HasValue;
                        return color.HasValue ? OfficeShapeFill.Solid(color.Value) : null;
                    case "blipFill" when deferPictures:
                        picture = child;
                        return null;
                    case "gradFill":
                    case "pattFill":
                    case "blipFill":
                        OfficeShapeFill? fill = ExcelDrawingFillXml.ReadNonSolid(child, element => ResolveColor(element, workbookPart), drawingPart);
                        unresolved = fill == null;
                        return fill;
                    case "grpFill":
                        OfficeXmlNode group = shapeProperties.Parent.Parent;
                        return group.Is(Xdr, "grpSp") ? ReadFill(group.Child(Xdr, "grpSpPr"), workbookPart, drawingPart, out unresolved, out picture, deferPictures) : null;
                }
            }

            // A reference to style 0 has no fill, whatever color it names.
            if (GetStyleReference(shapeProperties, "fillRef").Attribute("idx") == "0") return null;
            OfficeXmlNode styleColor = GetStyleColor(shapeProperties, "fillRef");
            if (styleColor.Exists) {
                OfficeColor? color = ResolveColor(styleColor, workbookPart);
                unresolved = !color.HasValue;
                return color.HasValue ? OfficeShapeFill.Solid(color.Value) : null;
            }
            // A style fill reference without a color cannot be painted from the shape alone.
            unresolved = GetStyleReference(shapeProperties, "fillRef").Exists;
            return null;
        }

        internal static ExcelDrawingOutline ReadOutline(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart) {
            OfficeXmlNode outline = shapeProperties.Child(A, "ln");
            if (outline.IsNone) {
                OfficeXmlNode styleLineFill = GetStyleColor(shapeProperties, "lnRef");
                if (styleLineFill.IsNone || GetStyleReference(shapeProperties, "lnRef").Attribute("idx") == "0") {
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
            OfficeLineMarkerKind startArrow = ReadArrow(outline.Child(A, "headEnd"));
            OfficeLineMarkerKind endArrow = ReadArrow(outline.Child(A, "tailEnd"));
            if (outline.Child(A, "noFill").Exists) {
                return new ExcelDrawingOutline(ExcelDrawingPaintKind.None, null, width, dash, cap, join, fromStyle: false, startArrow, endArrow);
            }

            OfficeXmlNode solidFill = outline.Child(A, "solidFill");
            if (solidFill.IsNone && outline.Child(A, "gradFill").IsNone && outline.Child(A, "pattFill").IsNone) {
                // A line that sets only width, dash or ends keeps the style's line color, as Excel draws it.
                OfficeXmlNode styleLine = GetStyleColor(shapeProperties, "lnRef");
                if (styleLine.Exists) solidFill = styleLine;
            }
            OfficeColor? color = solidFill.IsNone ? null : ResolveColor(solidFill, workbookPart);
            return new ExcelDrawingOutline(color.HasValue ? ExcelDrawingPaintKind.Solid : ExcelDrawingPaintKind.Unsupported,
                color, width, dash, cap, join, fromStyle: false, startArrow, endArrow);
        }

        /// <summary>The line width that the shape style takes from the workbook theme, in EMUs.</summary>
        internal static long? ReadStyleLineWidth(OfficeXmlNode shapeProperties, ExcelPartRef workbookPart) {
            int index = GetStyleReference(shapeProperties, "lnRef").Int32Attribute("idx") ?? 0;
            return index < 1 ? null : workbookPart.Theme.Root.Child(A, "themeElements").Child(A, "fmtScheme").Child(A, "lnStyleLst").Children(A, "ln").ToList()
                .ElementAtOrDefault(index - 1).Int64Attribute("w");
        }

        private static OfficeLineMarkerKind ReadArrow(OfficeXmlNode end) =>
            end.Exists && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(end.Attribute("type") ?? string.Empty, out OfficeLineMarkerKind kind)
                ? kind
                : OfficeLineMarkerKind.None;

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
        internal static OfficeAlignment? ReadTextAlignment(OfficeXmlNode textBody) {
            foreach (OfficeXmlNode paragraph in textBody.Children(A, "p")) {
                switch (paragraph.Child(A, "pPr").Attribute("algn")) {
                    case "l": return OfficeAlignment.Left;
                    case "ctr": return OfficeAlignment.Center;
                    case "r": return OfficeAlignment.Right;
                    case "just":
                    case "dist":
                    case "justLow":
                    case "thaiDist":
                        return OfficeAlignment.Justify;
                }
            }
            return null;
        }

        /// <summary>The body's vertical anchor, or null when it is not authored (DrawingML then anchors at the top).</summary>
        internal static OfficeDrawingTextDirection? ReadTextDirection(OfficeXmlNode bodyProperties) => bodyProperties.Attribute("vert") switch {
            "horz" => OfficeDrawingTextDirection.Horizontal,
            "vert" => OfficeDrawingTextDirection.Vertical,
            "vert270" => OfficeDrawingTextDirection.Vertical270,
            "wordArtVert" => OfficeDrawingTextDirection.WordArtVertical,
            "eaVert" => OfficeDrawingTextDirection.EastAsianVertical,
            "mongolianVert" => OfficeDrawingTextDirection.MongolianVertical,
            "wordArtVertRtl" => OfficeDrawingTextDirection.WordArtVerticalRightToLeft,
            _ => null
        };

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

        /// <summary>
        /// Reads the formatting that the first characters of a shape show: their own, then the defaults of their paragraph and
        /// of its list level.
        /// </summary>
        internal static ExcelRichTextRun? ReadFirstRunFormat(OfficeXmlNode textBody, ExcelPartRef workbookPart) {
            foreach (OfficeXmlNode paragraph in textBody.Children(A, "p")) {
                foreach (OfficeXmlNode child in paragraph.Children()) {
                    if (!child.Is(A, "r") && !child.Is(A, "fld") || string.IsNullOrEmpty(child.ChildText(A, "t"))) continue;
                    return ReadInheritedRun(child.Child(A, "rPr"), paragraph, workbookPart);
                }
            }
            return null;
        }

        /// <summary>The defaults that the list style of the text body has for the level of a paragraph.</summary>
        internal static OfficeXmlNode GetListLevel(OfficeXmlNode paragraph) {
            long level = (paragraph.Child(A, "pPr").Int32Attribute("lvl") ?? 0) + 1L;
            return paragraph.Parent.Child(A, "lstStyle").Child(A, "lvl" + level.ToString(CultureInfo.InvariantCulture) + "pPr");
        }

        /// <summary>Reads run properties with the defaults of their paragraph and of its list level for what they leave out.</summary>
        internal static ExcelRichTextRun ReadInheritedRun(OfficeXmlNode own, OfficeXmlNode paragraph, ExcelPartRef workbookPart) {
            ExcelRichTextRun format = ReadRun(own, string.Empty, workbookPart);
            // A switch that is authored as off is not switched on by a default.
            var switches = new HashSet<string>(new[] { "b", "i", "u", "strike" }.Where(name => own.Attribute(name) != null));
            Inherit(paragraph.Child(A, "pPr").Child(A, "defRPr"));
            Inherit(GetListLevel(paragraph).Child(A, "defRPr"));
            return format;

            void Inherit(OfficeXmlNode defaults) {
                if (defaults.IsNone) return;
                ExcelRichTextRun inherited = ReadRun(defaults, string.Empty, workbookPart);
                format.Color ??= inherited.Color;
                format.FontFamily ??= inherited.FontFamily;
                format.FontSize ??= inherited.FontSize;
                if (defaults.Attribute("b") != null && switches.Add("b")) format.Bold = inherited.Bold;
                if (defaults.Attribute("i") != null && switches.Add("i")) format.Italic = inherited.Italic;
                if (defaults.Attribute("u") != null && switches.Add("u")) format.Underline = inherited.Underline;
                if (defaults.Attribute("strike") != null && switches.Add("strike")) format.Strikethrough = inherited.Strikethrough;
            }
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
        internal static string? ResolveThemeFontFamily(string? family, ExcelPartRef workbookPart) {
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
    }
}
