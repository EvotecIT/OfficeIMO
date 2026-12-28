using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    // Excel refuses to open a workbook whose header or footer is longer than this.
    private const int MaximumHeaderFooterLength = 255;

    /// <summary>Moves the text of shapes, headers and footers to Excel, and counts the words that no Excel feature holds.</summary>
    private static void ConvertOdsTextOutsideCells(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, OdsExcelExportOptions options,
        ref int shapes, ref int headers, ref int shortenedHeaders, ref int omittedTexts, HashSet<XElement> headerFields, ref bool truncated) {
        var texts = new List<(XElement Shape, long Row, long Column, List<OdfOutsideText> Items)>();
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadSheet(source, odsSheet.Element, default)) {
            XElement? shape = item.Label == "Shape" && OdfTextTraversal.IsParagraph(item.Source)
                ? item.Source.Ancestors().TakeWhile(element => element != odsSheet.Element)
                    .FirstOrDefault(static element => element.Name.Namespace == OdfNamespaces.Draw && element.Name.LocalName is not ("text-box" or "image" or "a"))
                : null;
            if (shape == null) {
                // Comments become Excel comments; charts and formulas are reported as embedded objects.
                if (!item.Source.AncestorsAndSelf(OdfNamespaces.Office + "annotation").Any() && item.Label is not ("Chart" or "Formula")) omittedTexts++;
            } else if (texts.Count > 0 && texts[texts.Count - 1].Shape == shape) {
                texts[texts.Count - 1].Items.Add(item);
            } else {
                texts.Add((shape, item.Row, item.Column, new List<OdfOutsideText> { item }));
            }
        }
        foreach ((XElement shape, long row, long column, List<OdfOutsideText> items) in texts) {
            if (row >= options.MaxRows || column >= options.MaxColumns) {
                truncated = true;
                continue;
            }
            // Empty paragraphs are not listed as text, but they are lines of the shape too.
            var lines = new List<(XElement? Paragraph, string Text)>();
            foreach (OdfOutsideText item in items) {
                lines.AddRange(ReadEmptyLines(item.Source.ElementsBeforeSelf().Reverse()));
                lines.Add((item.Source, item.Text));
            }
            lines.AddRange(ReadEmptyLines(items[items.Count - 1].Source.ElementsAfterSelf()));
            OfficeLength x = ReadPosition(shape, "x"), y = ReadPosition(shape, "y");
            OfficeLength? width = ReadExtent(shape, "width"), height = ReadExtent(shape, "height");
            double rotation = ReadTransform(shape, ref x, ref y, ref width, ref height, asSeen: row >= 0);
            var settings = new ExcelShapeOptions {
                TextBox = true, Text = string.Join("\n", lines.Select(static line => line.Text)), Name = (string?)shape.Attribute(OdfNamespaces.Draw + "name"),
                Width = width, Height = height, Rotation = rotation,
                // The position of a shape in a cell is measured from the corner of that cell.
                OffsetX = row >= 0 ? x : OfficeLength.Zero, OffsetY = row >= 0 ? y : OfficeLength.Zero
            };
            ApplyShapeAppearance(source, shape, lines, settings);
            if (row >= 0) sheet.AddShape(checked((int)row + 1), checked((int)column + 1), settings);
            else sheet.AddShape(x, y, settings);
            shapes++;
        }

        XElement? master = OdfTextOutsideBlocks.FindMasterPage(source, odsSheet.Element);
        if (master == null) return;
        // The ordinary header and footer come first, because a page variant without its own text starts as a copy of them.
        foreach (XElement story in master.Elements().Where(static element => element.Name.Namespace == OdfNamespaces.Style)
            .OrderBy(static element => element.Name.LocalName is "header" or "footer" ? 0 : 1)) {
            ExcelSheetPageSetup setup = sheet.PageSetup;
            string kind = story.Name.LocalName;
            // LibreOffice and Excel hide the variants of a master whose pages all share the ordinary header, so hidden means unused.
            if (kind is not ("header" or "footer" or "header-first" or "footer-first" or "header-left" or "footer-left") ||
                !OdfBoolean.ReadCompatible((string?)story.Attribute(OdfNamespaces.Style + "display"), true)) continue;
            // Excel writes a bare first page element on every sheet, also when that page has the ordinary header.
            if (kind is not ("header" or "footer") && !story.HasElements && story.Attribute(OdfNamespaces.Style + "display") == null) continue;
            var sections = new[] { "region-left", "region-center", "region-right" }
                .Select(region => ReadHeaderFooter(source, story.Element(OdfNamespaces.Style + region))).ToArray();
            // A header without regions is centered.
            if (sections.All(static section => section.Length == 0)) sections[1] = ReadHeaderFooter(source, story);
            if (sections.All(static section => section.Length == 0)) {
                // An empty first or left page header means that those pages show none of the ordinary one.
                ExcelHeaderFooter common = kind.StartsWith("header", StringComparison.Ordinal) ? setup.Header : setup.Footer;
                if (kind is "header" or "footer" || string.IsNullOrEmpty(common.Left.Text + common.Center.Text + common.Right.Text)) continue;
            }
            if (sections.Sum(static section => section.Length == 0 ? 0 : section.Length + 2) > MaximumHeaderFooterLength) {
                shortenedHeaders++;
                continue;
            }
            if (kind.EndsWith("-first", StringComparison.Ordinal)) setup.DifferentFirstPage = true;
            if (kind.EndsWith("-left", StringComparison.Ordinal)) setup.DifferentOddAndEvenPages = true;
            ExcelHeaderFooter target = kind switch {
                "header" => setup.Header,
                "footer" => setup.Footer,
                "header-first" => setup.FirstPageHeader,
                "footer-first" => setup.FirstPageFooter,
                "header-left" => setup.EvenPageHeader,
                _ => setup.EvenPageFooter
            };
            target.Left.Text = sections[0];
            target.Center.Text = sections[1];
            target.Right.Text = sections[2];
            headerFields.UnionWith(story.Descendants().Where(static field => OdfTextField.TryGetKind(field.Name, out OdfTextFieldKind fieldKind) &&
                fieldKind is OdfTextFieldKind.PageNumber or OdfTextFieldKind.PageCount or OdfTextFieldKind.Date or OdfTextFieldKind.Time));
            headers++;
        }
    }

    /// <summary>Reads the file name a header or footer was saved with, for a spreadsheet that was not opened from a file.</summary>
    private static string? ReadStoredFileName(OdsDocument source) {
        List<XElement> fields = source.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "master-styles")?
            .Descendants(OdfNamespaces.Text + "file-name").ToList() ?? new List<XElement>();
        // A name alone would put the folder of the running program in front of a path field.
        return fields.All(static field => (string?)field.Attribute(OdfNamespaces.Text + "display") is "name" or "name-and-extension")
            ? fields.Where(static field => (string?)field.Attribute(OdfNamespaces.Text + "display") == "name-and-extension").Select(ReadStoredName).FirstOrDefault(static name => name != null) : null;
    }

    // LibreOffice saves question marks in place of the words of fields in headers.
    private static string? ReadStoredName(XElement field) => field.Value.Trim() is { Length: > 0 } name && name.Trim('?').Length > 0 ? name : null;

    private static IEnumerable<(XElement? Paragraph, string Text)> ReadEmptyLines(IEnumerable<XElement> elements) => elements
        .TakeWhile(static element => OdfTextTraversal.IsParagraph(element) && string.IsNullOrWhiteSpace(OdfTextCodec.Read(element))).Select(static element => ((XElement?)element, string.Empty));

    /// <summary>Reads the text formats that add words of their own. An empty code means that Excel cannot hold the format.</summary>
    private static IReadOnlyDictionary<string, string> ReadOdsTextFormats(OdsDocument source) {
        var formats = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach ((string part, string container) in new[] { ("content.xml", "automatic-styles"), ("styles.xml", "automatic-styles"), ("styles.xml", "styles") })
            foreach (XElement style in source.GetExistingXml(part)?.Root?.Element(OdfNamespaces.Office + container)?
                .Elements(OdfNamespaces.Number + "text-style") ?? Enumerable.Empty<XElement>()) {
                string? name = (string?)style.Attribute(OdfNamespaces.Style + "name");
                if (name == null || formats.ContainsKey(name) || (!style.Elements(OdfNamespaces.Number + "text").Any(static text => text.Value.Length > 0) && !style.Elements(OdfNamespaces.Style + "map").Any())) continue;
                formats.Add(name, OdsDataStyle.TryGetExcelTextFormatCode(style, source.Styles, out string code) ? code : string.Empty);
            }
        return formats;
    }

    private static OfficeLength ReadPosition(XElement shape, string name) {
        OfficeLength? value = ReadLength(shape, name) ?? (new[] { ReadLength(shape, name + "1"), ReadLength(shape, name + "2") }
            .Where(static end => end.HasValue).OrderBy(static end => end!.Value.ToEmus()).FirstOrDefault());
        return value.HasValue && value.Value.ToEmus() > 0 ? value.Value : OfficeLength.Zero;
    }

    private static OfficeLength? ReadExtent(XElement shape, string name) =>
        ReadLength(shape, name) is OfficeLength value && value.ToEmus() > 0 ? value : null;

    /// <summary>Moves the place of a turned or moved shape to the frame it is turned in, and returns the turn in degrees.
    /// Excel measures a shape in a cell as it is seen, where a quarter turn exchanges its sides.</summary>
    private static double ReadTransform(XElement shape, ref OfficeLength x, ref OfficeLength y, ref OfficeLength? width, ref OfficeLength? height, bool asSeen) {
        if (width == null || height == null) return 0D;
        try {
            OfficeTransform transform = OfficeTransform.Identity;
            foreach (XElement element in shape.AncestorsAndSelf().Where(static element => element.Name.Namespace == OdfNamespaces.Draw))
                transform = transform.Then(OdfDrawingTransform.Parse((string?)element.Attribute(OdfNamespaces.Draw + "transform")));
            if (transform == OfficeTransform.Identity) return 0D;
            double left = ReadLength(shape, "x")?.ToPoints() ?? 0D, top = ReadLength(shape, "y")?.ToPoints() ?? 0D;
            OfficePoint center = transform.TransformPoint(new OfficePoint(left + width.Value.ToPoints() / 2D, top + height.Value.ToPoints() / 2D));
            double newWidth = width.Value.ToPoints() * Math.Sqrt(transform.M11 * transform.M11 + transform.M12 * transform.M12);
            double newHeight = height.Value.ToPoints() * Math.Sqrt(transform.M21 * transform.M21 + transform.M22 * transform.M22);
            if (!(newWidth > 0.001D && newHeight > 0.001D && newWidth < 100000D && newHeight < 100000D && Math.Abs(center.X) < 1000000D && Math.Abs(center.Y) < 1000000D)) return 0D;
            (width, height) = (OfficeLength.Points(newWidth), OfficeLength.Points(newHeight));
            double rotation = Math.Atan2(transform.M12, transform.M11) * 180D / Math.PI;
            bool quarter = ExcelDrawingAnchorGeometry.IsQuarterTurn(ExcelDrawingAnchorGeometry.RotationUnits(rotation));
            // The outline is what has to start inside the sheet, a little inside so that rounding cannot move it out.
            double seenX = Math.Max(0D, center.X - (quarter ? newHeight : newWidth) / 2D), seenY = Math.Max(0D, center.Y - (quarter ? newWidth : newHeight) / 2D);
            if (quarter && !asSeen) {
                seenX = Math.Max(0.001D, seenX) + (newHeight - newWidth) / 2D;
                seenY = Math.Max(0.001D, seenY) + (newWidth - newHeight) / 2D;
            }
            (x, y) = (OfficeLength.Points(seenX), OfficeLength.Points(seenY));
            return rotation;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or OverflowException) {
            return 0D;
        }
    }

    private static OfficeLength? ReadLength(XElement shape, string name) =>
        OdfLength.ParseOfficeLength((string?)shape.Attribute(OdfNamespaces.Svg + name));

    /// <summary>Writes a header or footer region with the Excel codes for its page, date and name fields.</summary>
    private static string ReadHeaderFooter(OdsDocument source, XElement? region) {
        if (region == null) return string.Empty;
        return string.Join("\n", region.Elements().Where(OdfTextTraversal.IsParagraph).Select(paragraph => {
            var copy = new XElement(paragraph);
            foreach (XElement field in copy.Descendants().Where(static element => element.Name.Namespace == OdfNamespaces.Text).ToList()) {
                // A fixed date or time keeps the words it was saved with.
                if (OdfBoolean.ReadCompatible((string?)field.Attribute(OdfNamespaces.Text + "fixed"), false)) continue;
                string? display = (string?)field.Attribute(OdfNamespaces.Text + "display");
                // Excel has no code for the title or for a file name without its extension.
                string? words = field.Name.LocalName switch {
                    "title" => source.Properties.Title,
                    "file-name" when display == "name" => source.FilePath != null ? Path.GetFileNameWithoutExtension(source.FilePath) : ReadStoredName(field),
                    _ => null
                };
                if (!string.IsNullOrWhiteSpace(words)) {
                    field.ReplaceWith(new XText(words!));
                    continue;
                }
                string? code = field.Name.LocalName switch {
                    "file-name" when display == "path" => "Z",
                    "file-name" when display == "full" => "Z\u0001F",
                    // Excel adds a signed number that follows the code to the page number.
                    "page-number" => "P" + (int.TryParse((string?)field.Attribute(OdfNamespaces.Text + "page-adjust"), NumberStyles.AllowLeadingSign,
                        CultureInfo.InvariantCulture, out int adjustment) && adjustment != 0 ? adjustment.ToString("+0;-0", CultureInfo.InvariantCulture) : string.Empty),
                    "page-count" => "N",
                    "date" => "D",
                    "time" => "T",
                    "sheet-name" => "A",
                    "file-name" => "F",
                    _ => null
                };
                if (code != null) field.ReplaceWith(new XText("\u0001" + code));
            }
            string text = OdfTextCodec.Read(copy);
            return text.Replace("&", "&&").Replace('\u0001', '&');
        })).Trim();
    }
}
