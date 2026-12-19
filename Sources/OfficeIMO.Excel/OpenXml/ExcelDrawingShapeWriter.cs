using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>Writes the fill, outline and text of a worksheet shape (<c>xdr:sp</c>) in schema order.</summary>
    internal static class ExcelDrawingShapeWriter {
        /// <summary>The children of <c>xdr:spPr</c> (CT_ShapeProperties); fill choices share a slot.</summary>
        private static readonly OfficeXmlChildOrder ShapePropertiesOrder = new(
            new[] { A, A, A, A, A, A, A, A, A, A, A, A, A, A, A },
            new[] { "xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst" },
            new[] { 0, 1, 1, 2, 2, 2, 2, 2, 2, 3, 4, 4, 5, 6, 7 });

        /// <summary>The children of <c>a:ln</c> (CT_LineProperties); fill, dash and join choices each share a slot.</summary>
        private static readonly OfficeXmlChildOrder OutlineOrder = new(
            new[] { A, A, A, A, A, A, A, A, A, A, A },
            new[] { "noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd" },
            new[] { 0, 0, 0, 0, 1, 1, 2, 2, 2, 3, 4 });

        /// <summary>The children of <c>xdr:sp</c> (CT_Shape).</summary>
        private static readonly OfficeXmlChildOrder ShapeOrder = new(
            new[] { Xdr, Xdr, Xdr, Xdr, Xdr },
            new[] { "nvSpPr", "spPr", "style", "txBody", "extLst" });

        /// <summary>The children of <c>a:p</c> (CT_TextParagraph).</summary>
        private static readonly OfficeXmlChildOrder ParagraphOrder = new(
            new[] { A, A, A, A, A },
            new[] { "pPr", "r", "br", "fld", "endParaRPr" },
            new[] { 0, 1, 1, 1, 2 });

        /// <summary>Sets the fill of shape or group properties, or <c>a:noFill</c> when <paramref name="fill"/> is null.</summary>
        /// <param name="shapeProperties">The <c>xdr:spPr</c> or <c>xdr:grpSpPr</c>.</param>
        /// <param name="fill">The fill to write.</param>
        /// <param name="theme">Supplies the status colors, which have no native theme slot.</param>
        /// <param name="createBlip">Stores a picture fill's image in the drawing part and returns the blip for a blip fill.</param>
        internal static void SetFill(OfficeXmlNode shapeProperties, OfficeShapeFill? fill, OfficeTheme theme,
            Func<OfficeXmlNode, byte[], string?, OfficeXmlNode> createBlip) =>
            shapeProperties.SetOrdered(ExcelDrawingFillXml.Create(shapeProperties, fill, theme, createBlip), ShapePropertiesOrder);

        /// <summary>Sets the arrowheads of a line; <see cref="OfficeLineMarkerKind.None"/> removes one.</summary>
        internal static void SetArrows(OfficeXmlNode shapeProperties, OfficeLineMarkerKind start, OfficeLineMarkerKind end) {
            OfficeXmlNode outline = GetOrAddOutline(shapeProperties);
            SetArrow(outline, "headEnd", start);
            SetArrow(outline, "tailEnd", end);
        }

        private static void SetArrow(OfficeXmlNode outline, string localName, OfficeLineMarkerKind kind) {
            if (kind == OfficeLineMarkerKind.None) {
                outline.RemoveChild(A, localName);
                return;
            }
            outline.SetOrdered(outline.New(A, localName).Attr("type", kind.ToOpenXmlToken()), OutlineOrder);
        }

        /// <summary>Sets the outline paint: a solid line, or <c>a:noFill</c> when <paramref name="color"/> is null.</summary>
        internal static void SetOutlineColor(OfficeXmlNode shapeProperties, OfficeColor? color, OfficeTheme theme) {
            OfficeXmlNode outline = GetOrAddOutline(shapeProperties);
            OfficeXmlNode fill = color.HasValue ? NewSolidFill(outline, color.Value, theme) : outline.New(A, "noFill");
            outline.SetOrdered(fill, OutlineOrder);
        }

        internal static void SetOutlineWidth(OfficeXmlNode shapeProperties, long widthEmu) =>
            GetOrAddOutline(shapeProperties).SetInt64Attribute("w", widthEmu);

        internal static void SetOutlineDash(OfficeXmlNode shapeProperties, OfficeStrokeDashStyle dashStyle) =>
            GetOrAddOutline(shapeProperties).SetOrdered(shapeProperties.NewVal(A, "prstDash", MapDashStyle(dashStyle)), OutlineOrder);

        private static OfficeXmlNode GetOrAddOutline(OfficeXmlNode shapeProperties) {
            OfficeXmlNode outline = shapeProperties.Child(A, "ln");
            return outline.Exists ? outline : shapeProperties.InsertOrdered(shapeProperties.New(A, "ln"), ShapePropertiesOrder);
        }

        internal static OfficeXmlNode NewSolidFill(OfficeXmlNode context, OfficeColor color, OfficeTheme theme) {
            OfficeXmlNode fill = context.New(A, "solidFill");
            return fill.With(ExcelDrawingFillXml.NewColor(fill, color, theme));
        }

        /// <summary>The shape's text body, created with Excel's text-box body properties when the shape has none.</summary>
        internal static OfficeXmlNode GetOrAddTextBody(OfficeXmlNode shape) {
            OfficeXmlNode body = shape.Child(Xdr, "txBody");
            if (body.Exists) return body;
            body = shape.New(Xdr, "txBody");
            body.With(
                body.New(A, "bodyPr").Attr("vertOverflow", "clip").Attr("horzOverflow", "clip").Attr("wrap", "square").Attr("rtlCol", "0"),
                body.New(A, "lstStyle"));
            return shape.InsertOrdered(body, ShapeOrder);
        }

        /// <summary>
        /// Replaces the paragraphs with <paramref name="runs"/>; each <c>\n</c> in a run's text starts a new paragraph.
        /// Every paragraph gets <paramref name="alignment"/>, or the first existing paragraph's properties when it is null.
        /// </summary>
        internal static void SetText(OfficeXmlNode shape, IReadOnlyList<ExcelRichTextRun> runs, OfficeAlignment? alignment, OfficeTheme theme) {
            OfficeXmlNode body = GetOrAddTextBody(shape);
            OfficeXmlNode template = body.Child(A, "p").Child(A, "pPr");
            OfficeXmlNode templateCopy = template.Exists ? template.Clone() : default;
            body.RemoveChildren(A, "p");

            OfficeXmlNode paragraph = AddParagraph(body, templateCopy, alignment);
            ExcelRichTextRun? lastRun = null;
            foreach (ExcelRichTextRun run in runs) {
                if (run == null) throw new ArgumentException("Text runs cannot contain null entries.", nameof(runs));
                lastRun = run;
                string[] lines = (run.Text ?? string.Empty).Replace("\r\n", "\n").Split('\n');
                for (int index = 0; index < lines.Length; index++) {
                    if (index > 0) {
                        AppendEndParagraphProperties(paragraph, run, theme);
                        paragraph = AddParagraph(body, templateCopy, alignment);
                    }
                    // The paragraph is new and gets its end properties only when it is closed, so runs append in order.
                    if (lines[index].Length > 0) paragraph.Append(NewRun(paragraph, run, lines[index], theme));
                }
            }
            if (paragraph.Child(A, "r").IsNone && lastRun != null) AppendEndParagraphProperties(paragraph, lastRun, theme);
        }

        /// <summary>Sets the alignment of every paragraph.</summary>
        internal static void SetAlignment(OfficeXmlNode shape, OfficeAlignment alignment) {
            OfficeXmlNode body = GetOrAddTextBody(shape);
            if (body.Child(A, "p").IsNone) AddParagraph(body, default, alignment);
            foreach (OfficeXmlNode paragraph in body.Children(A, "p")) {
                OfficeXmlNode properties = paragraph.Child(A, "pPr");
                if (properties.IsNone) properties = paragraph.InsertOrdered(paragraph.New(A, "pPr"), ParagraphOrder);
                properties.SetAttribute("algn", ToAlignmentToken(alignment));
            }
        }

        internal static void SetVerticalAlignment(OfficeXmlNode shape, OfficeTextVerticalAlignment alignment) {
            OfficeXmlNode body = GetOrAddTextBody(shape);
            OfficeXmlNode properties = body.Child(A, "bodyPr");
            if (properties.IsNone) properties = body.InsertBefore(body.New(A, "bodyPr"), body.FirstChild);
            properties.SetAttribute("anchor", alignment switch {
                OfficeTextVerticalAlignment.Center => "ctr",
                OfficeTextVerticalAlignment.Bottom => "b",
                _ => "t"
            });
        }

        internal static void SetTextDirection(OfficeXmlNode shape, OfficeDrawingTextDirection? direction) {
            OfficeXmlNode body = GetOrAddTextBody(shape);
            OfficeXmlNode properties = body.Child(A, "bodyPr");
            if (properties.IsNone) properties = body.InsertBefore(body.New(A, "bodyPr"), body.FirstChild);
            properties.SetAttribute("vert", direction.HasValue ? ToTextDirectionToken(direction.Value) : null);
        }

        internal static string ToTextDirectionToken(OfficeDrawingTextDirection direction) => direction switch {
            OfficeDrawingTextDirection.Vertical => "vert",
            OfficeDrawingTextDirection.Vertical270 => "vert270",
            OfficeDrawingTextDirection.WordArtVertical => "wordArtVert",
            OfficeDrawingTextDirection.EastAsianVertical => "eaVert",
            OfficeDrawingTextDirection.MongolianVertical => "mongolianVert",
            OfficeDrawingTextDirection.WordArtVerticalRightToLeft => "wordArtVertRtl",
            _ => "horz"
        };

        private static OfficeXmlNode AddParagraph(OfficeXmlNode body, OfficeXmlNode templateProperties, OfficeAlignment? alignment) {
            OfficeXmlNode paragraph = body.New(A, "p");
            OfficeXmlNode properties = templateProperties.Exists ? templateProperties.Clone() : paragraph.New(A, "pPr");
            if (alignment.HasValue) properties.SetAttribute("algn", ToAlignmentToken(alignment.Value));
            paragraph.Append(properties);
            OfficeXmlNode extensions = body.Child(A, "extLst");
            return extensions.Exists ? body.InsertBefore(paragraph, extensions) : body.Append(paragraph);
        }

        private static OfficeXmlNode NewRun(OfficeXmlNode context, ExcelRichTextRun run, string text, OfficeTheme theme) {
            OfficeXmlNode element = context.New(A, "r");
            return element.With(NewRunProperties(element, "rPr", run, theme), element.NewText(A, "t", text));
        }

        private static void AppendEndParagraphProperties(OfficeXmlNode paragraph, ExcelRichTextRun run, OfficeTheme theme) =>
            paragraph.SetOrdered(NewRunProperties(paragraph, "endParaRPr", run, theme), ParagraphOrder);

        private static OfficeXmlNode NewRunProperties(OfficeXmlNode context, string localName, ExcelRichTextRun run, OfficeTheme theme) {
            OfficeXmlNode properties = context.New(A, localName).Attr("lang", "en-US");
            if (run.FontSize is OfficeLength size) {
                properties.SetInt32Attribute("sz", checked((int)Math.Round(size.ToPoints() * 100D)));
            }
            if (run.BoldSpecified) properties.SetAttribute("b", run.Bold ? "1" : "0");
            if (run.ItalicSpecified) properties.SetAttribute("i", run.Italic ? "1" : "0");
            if (run.UnderlineSpecified) {
                properties.SetAttribute("u", !run.Underline ? "none"
                    : run.UnderlineStyle is OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.DoubleAccounting ? "dbl" : "sng");
            }
            if (run.StrikethroughSpecified) properties.SetAttribute("strike", run.Strikethrough ? "sngStrike" : "noStrike");
            if (run.Color is OfficeColor color) properties.Append(NewSolidFill(properties, color, theme));
            if (!string.IsNullOrWhiteSpace(run.FontFamily)) {
                properties.Append(properties.New(A, "latin").Attr("typeface", run.FontFamily!.Trim()));
            }
            return properties;
        }

        private static string ToAlignmentToken(OfficeAlignment alignment) => alignment switch {
            OfficeAlignment.Center => "ctr",
            OfficeAlignment.Right => "r",
            OfficeAlignment.Justify => "just",
            OfficeAlignment.Distribute => "dist",
            _ => "l"
        };

        /// <summary>Formats a clockwise rotation as the DrawingML angle in 60,000ths of a degree.</summary>
        internal static string FormatRotation(double degrees) =>
            ((int)Math.Round(degrees * 60000.0)).ToString(CultureInfo.InvariantCulture);
    }
}
