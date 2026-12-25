using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Writes the text of shapes, headers and footers to the sheet, and reports the words that ODS has no place for.</summary>
    private static void ConvertExcelTextOutsideCells(ExcelSheet source, int ordinal, OdsDocument target, OdsSheet sheet,
        ExcelOdsExportOptions options, Dictionary<string, string> styles, HashSet<(int Row, int Column)> cells,
        ref long materializedCells, ref bool truncated, OdfConversionReport report) {
        int written = 0, skipped = 0;
        foreach ((ExcelWorksheetDrawingObjectInfo shape, string text, ExcelRichTextRun format) in source.GetPlacedShapeTexts()) {
            XElement container;
            (int X, int Y) position = shape.Absolute ?? (shape.OffsetXPixels, shape.OffsetYPixels);
            if (shape.Absolute.HasValue) {
                container = EnsureSheetShapes(sheet.Element);
            } else {
                bool added = !cells.Contains((shape.Row, shape.Column));
                if (shape.Row < 1 || shape.Column < 1 || shape.Row > options.MaxRows || shape.Column > options.MaxColumns ||
                    added && materializedCells >= options.MaxCells) {
                    skipped++;
                    truncated = true;
                    continue;
                }
                if (added) {
                    cells.Add((shape.Row, shape.Column));
                    materializedCells++;
                }
                container = sheet.Cell(shape.Row - 1L, shape.Column - 1L).Element;
            }
            container.Add(CreateTextShape(target, shape, position, text, format, styles));
            written++;
        }
        if (written > 0) report.Add("drawing-objects", OdfConversionMappingStatus.Approximated, written,
            "Shapes, text boxes and SmartArt on worksheet '" + source.Name + "' keep their text, place, size and solid colors. Other forms than ellipses become rectangles, and formatting inside the text follows its first characters.");
        if (skipped > 0) report.Add("drawing-objects", OdfConversionMappingStatus.Skipped, skipped,
            "Shapes with text on worksheet '" + source.Name + "' that start outside the configured conversion limits were omitted.");

        int headers = ConvertExcelHeadersFooters(source, ordinal, target, sheet);
        if (headers > 0) report.Add("headers-footers", OdfConversionMappingStatus.Approximated, headers,
            "Headers and footers of worksheet '" + source.Name + "' keep their text and their page, date, time, sheet and file name fields. Their text formatting is omitted.");
        ExcelSheet.ExcelHeaderFooterInfo info = source.GetHeaderFooter();
        AddUnsupported(report, "headers-footers", (info.HeaderHasPicturePlaceholder ? 1 : 0) + (info.FooterHasPicturePlaceholder ? 1 : 0),
            "Pictures in the header or footer of worksheet '" + source.Name + "' are not carried into the ODS file.");
        AddUnsupported(report, "form-controls", source.CountFormControls(),
            "Form and ActiveX controls on worksheet '" + source.Name + "', including their captions, are not carried into the ODS file.");
    }

    /// <summary>The shapes of a sheet come after its source and form descriptions and before its columns.</summary>
    private static XElement EnsureSheetShapes(XElement table) {
        XElement? shapes = table.Element(OdfNamespaces.Table + "shapes");
        if (shapes != null) return shapes;
        shapes = new XElement(OdfNamespaces.Table + "shapes");
        XElement? before = table.Elements().LastOrDefault(static element => element.Name == OdfNamespaces.Office + "forms" ||
            element.Name.Namespace == OdfNamespaces.Table && element.Name.LocalName is "title" or "desc" or "table-source" or "scenario");
        if (before == null) table.AddFirst(shapes);
        else before.AddAfterSelf(shapes);
        return shapes;
    }

    private static XElement CreateTextShape(OdsDocument target, ExcelWorksheetDrawingObjectInfo shape, (int X, int Y) position,
        string text, ExcelRichTextRun format, Dictionary<string, string> styles) {
        OfficeColor? fill = ReadVisibleColor(shape.FillColorArgb), stroke = ReadVisibleColor(shape.StrokeColorArgb), color = ReadVisibleColor(format.Color?.ToArgbHex());
        // Text without a color of its own takes the one that the shape's style names, which is white in Excel's default shapes.
        // That white needs the fill it was written for.
        if (color == null && fill != null && shape.Source.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "style").Child(OfficeXmlNamespaces.DrawingML, "fontRef")
            .Child(OfficeXmlNamespaces.DrawingML, "schemeClr").Attribute("val") is "lt1" or "bg1") color = OfficeColor.White;
        OfficeXmlNode body = shape.Source.Child(OfficeXmlNamespaces.SpreadsheetDrawing, "txBody");
        string horizontal = ExcelDrawingShapeReader.ReadTextAlignment(body) switch {
            OfficeAlignment.Center => "center",
            OfficeAlignment.Right => "end",
            OfficeAlignment.Justify => "justify",
            _ => "start"
        };
        string vertical = ExcelDrawingShapeReader.ReadVerticalAlignment(body.Child(OfficeXmlNamespaces.DrawingML, "bodyPr")) switch {
            OfficeTextVerticalAlignment.Center => "middle",
            OfficeTextVerticalAlignment.Bottom => "bottom",
            _ => "top"
        };
        string graphic = GetSharedStyle(styles, FormattableString.Invariant($"g|{shape.FillColorArgb}|{shape.StrokeColorArgb}|{shape.StrokeWidth}|{vertical}"), () => {
            OdfStyle style = target.Styles.CreateAutomatic(OdfStyleFamily.Graphic, "ofGr");
            void Set(XName name, string value) => style.SetProperty(OdfNamespaces.Style + "graphic-properties", name, value);
            Set(OdfNamespaces.Draw + "fill", fill == null ? "none" : "solid");
            if (fill != null) {
                Set(OdfNamespaces.Draw + "fill-color", OdfColor.Format(fill)!);
                if (ReadOpacity(shape.FillColorArgb) is { } opacity) Set(OdfNamespaces.Draw + "opacity", opacity);
            }
            Set(OdfNamespaces.Draw + "stroke", stroke == null ? "none" : "solid");
            if (stroke != null) {
                Set(OdfNamespaces.Svg + "stroke-color", OdfColor.Format(stroke)!);
                if (ReadOpacity(shape.StrokeColorArgb) is { } opacity) Set(OdfNamespaces.Svg + "stroke-opacity", opacity);
                if (shape.StrokeWidth > 0) Set(OdfNamespaces.Svg + "stroke-width", OdfLength.From(OfficeLength.Pixels(shape.StrokeWidth)).ToString());
            }
            Set(OdfNamespaces.Draw + "textarea-vertical-align", vertical);
            return style.Name;
        });
        string paragraph = GetSharedStyle(styles, FormattableString.Invariant(
            $"p|{color}|{horizontal}|{format.FontFamily}|{format.FontSize?.ToPoints()}|{format.Bold}|{format.Italic}|{format.Underline}|{format.Strikethrough}"), () => {
            OdfStyle style = target.Styles.CreateAutomatic(OdfStyleFamily.Paragraph, "ofP");
            style.TextAlign = horizontal;
            if (color != null) style.Color = color;
            if (!string.IsNullOrWhiteSpace(format.FontFamily)) style.FontFamily = format.FontFamily;
            if (format.FontSize != null) style.FontSize = format.FontSize;
            if (format.Bold) style.Bold = true;
            if (format.Italic) style.Italic = true;
            if (format.Underline) style.Underline = true;
            if (format.Strikethrough) style.Strikethrough = true;
            return style.Name;
        });

        bool ellipse = shape.ShapeKind == OfficeShapeKind.Ellipse;
        var element = new XElement(OdfNamespaces.Draw + (ellipse ? "ellipse" : "frame"),
            new XAttribute(OdfNamespaces.Draw + "name", shape.Name),
            new XAttribute(OdfNamespaces.Draw + "style-name", graphic));
        OdfShape.ApplyBounds(element, new OfficeRect(OfficeLength.Pixels(Math.Max(0, position.X)), OfficeLength.Pixels(Math.Max(0, position.Y)),
            OfficeLength.Pixels(shape.WidthPixels), OfficeLength.Pixels(shape.HeightPixels)));
        XElement holder = element;
        if (!ellipse) element.Add(holder = new XElement(OdfNamespaces.Draw + "text-box"));
        foreach (string line in text.Replace("\r\n", "\n").Split('\n')) {
            var item = new XElement(OdfNamespaces.Text + "p", new XAttribute(OdfNamespaces.Text + "style-name", paragraph));
            OdfTextCodec.Append(item, line);
            holder.Add(item);
        }
        return element;
    }

    private static string GetSharedStyle(Dictionary<string, string> styles, string key, Func<string> create) {
        if (!styles.TryGetValue(key, out string? name)) styles.Add(key, name = create());
        return name;
    }

    /// <summary>The opacity of a translucent color, or null for a solid one.</summary>
    private static string? ReadOpacity(string? argb) => argb?.Length == 8 && byte.TryParse(argb.Substring(0, 2), NumberStyles.HexNumber,
        CultureInfo.InvariantCulture, out byte alpha) && alpha < 255 ? OdfOpacity.Format(alpha / 255D) : null;

    // The color text starts with the opacity, which ODS keeps apart from the color.
    private static OfficeColor? ReadVisibleColor(string? argb) => argb?.Length == 8 && !argb.StartsWith("00", StringComparison.Ordinal) &&
        OfficeColor.TryParse("#" + argb.Substring(2), out OfficeColor color) ? color : null;

    /// <summary>Gives a sheet with a header or footer a page style of its own and returns the number of headers and footers written.</summary>
    private static int ConvertExcelHeadersFooters(ExcelSheet source, int ordinal, OdsDocument target, OdsSheet sheet) {
        ExcelSheet.ExcelHeaderFooterInfo info = source.GetHeaderFooter();
        int written = 0;
        var stories = new List<XElement>();
        void Add(string kind, params string[][] pages) {
            // The ordinary story, the one of even pages and the one of the first page; null when those pages share the ordinary one.
            XElement[] created = pages.Select((sections, index) => CreateStory(kind + (index == 0 ? "" : index == 1 ? "-left" : "-first"), sections)).ToArray();
            int filled = created.Count(static story => story.HasElements);
            if (filled == 0) return;
            stories.AddRange(created.Where((_, index) => index == 0 || index == 1 && info.DifferentOddAndEvenPages || index == 2 && info.DifferentFirstPage));
            written += filled;
        }
        XElement CreateStory(string name, string[] sections) => new(OdfNamespaces.Style + name,
            new[] { "region-left", "region-center", "region-right" }.Zip(sections.Select(ExcelSheet.ReadHeaderFooterParts), (region, parts) =>
                // A section can hold nothing but a font and a line break.
                parts.All(static part => part.Field == '\0' && string.IsNullOrWhiteSpace(part.Text)) ? null : new XElement(OdfNamespaces.Style + region, CreateHeaderFooterParagraphs(parts, source.Name))));
        string[] When(bool used, params string[] sections) => used ? sections : Array.Empty<string>();
        Add("header", new[] { info.HeaderLeft, info.HeaderCenter, info.HeaderRight },
            When(info.DifferentOddAndEvenPages, info.EvenHeaderLeft, info.EvenHeaderCenter, info.EvenHeaderRight),
            When(info.DifferentFirstPage, info.FirstHeaderLeft, info.FirstHeaderCenter, info.FirstHeaderRight));
        Add("footer", new[] { info.FooterLeft, info.FooterCenter, info.FooterRight },
            When(info.DifferentOddAndEvenPages, info.EvenFooterLeft, info.EvenFooterCenter, info.EvenFooterRight),
            When(info.DifferentFirstPage, info.FirstFooterLeft, info.FirstFooterCenter, info.FirstFooterRight));
        if (written == 0) return 0;

        XElement root = target.GetXml("styles.xml").Root!;
        XElement masters = root.Element(OdfNamespaces.Office + "master-styles")!;
        // Sheets without a page style of their own use the first one, which stays without a header.
        if (!masters.HasElements) AddPageStyle(root, masters, "Default", "ofPageDefault");
        string suffix = ordinal.ToString(CultureInfo.InvariantCulture);
        AddPageStyle(root, masters, "PageStyle" + suffix, "ofPage" + suffix, stories.ToArray());
        target.MarkPartDirty("styles.xml");
        target.Styles.EnsureAutomaticStyle(sheet.Element, OdfNamespaces.Table + "style-name", OdfStyleFamily.Table, "ofTable")
            .Element.SetAttributeValue(OdfNamespaces.Style + "master-page-name", "PageStyle" + suffix);
        return written;
    }

    private static void AddPageStyle(XElement root, XElement masters, string name, string layout, params XElement[] stories) {
        XElement Area(string area) => new(OdfNamespaces.Style + area, new XElement(OdfNamespaces.Style + "header-footer-properties",
            new XAttribute(OdfNamespaces.Fo + "min-height", "0.75cm"),
            new XAttribute(OdfNamespaces.Fo + (area == "header-style" ? "margin-bottom" : "margin-top"), "0.25cm")));
        root.Element(OdfNamespaces.Office + "automatic-styles")!.Add(new XElement(OdfNamespaces.Style + "page-layout",
            new XAttribute(OdfNamespaces.Style + "name", layout),
            stories.Length == 0 ? null : new[] { Area("header-style"), Area("footer-style") }));
        masters.Add(new XElement(OdfNamespaces.Style + "master-page", new XAttribute(OdfNamespaces.Style + "name", name),
            new XAttribute(OdfNamespaces.Style + "page-layout-name", layout), stories));
    }

    private static List<XElement> CreateHeaderFooterParagraphs(IReadOnlyList<(char Field, string Text)> parts, string sheetName) {
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        var paragraphs = new List<XElement> { paragraph };
        foreach ((char field, string text) in parts) {
            XElement? element = field switch {
                'P' => new XElement(OdfNamespaces.Text + "page-number",
                    int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int adjustment) && adjustment != 0
                        ? new XAttribute(OdfNamespaces.Text + "page-adjust", adjustment.ToString(CultureInfo.InvariantCulture)) : null, "1"),
                'N' => new XElement(OdfNamespaces.Text + "page-count", "1"),
                'D' => new XElement(OdfNamespaces.Text + "date"),
                'T' => new XElement(OdfNamespaces.Text + "time"),
                'A' => new XElement(OdfNamespaces.Text + "sheet-name", sheetName),
                'F' => new XElement(OdfNamespaces.Text + "file-name", new XAttribute(OdfNamespaces.Text + "display", "name-and-extension")),
                'Z' => new XElement(OdfNamespaces.Text + "file-name", new XAttribute(OdfNamespaces.Text + "display", "path")),
                _ => null
            };
            if (element != null) {
                paragraph.Add(element);
                continue;
            }
            string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (int index = 0; index < lines.Length; index++) {
                if (index > 0) paragraphs.Add(paragraph = new XElement(OdfNamespaces.Text + "p"));
                OdfTextCodec.Append(paragraph, lines[index]);
            }
        }
        return paragraphs;
    }
}
