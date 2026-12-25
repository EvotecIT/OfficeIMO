using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    // Excel refuses to open a workbook whose header or footer is longer than this.
    private const int MaximumHeaderFooterLength = 255;

    /// <summary>Moves the text of shapes, headers and footers to Excel, and counts the words that no Excel feature holds.</summary>
    private static void ConvertOdsTextOutsideCells(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, OdsExcelExportOptions options,
        ref int shapes, ref int headers, ref int shortenedHeaders, ref int omittedTexts, ref bool truncated) {
        var texts = new List<(XElement Shape, long Row, long Column, List<string> Lines)>();
        foreach (OdfOutsideText item in OdfTextOutsideBlocks.ReadSheet(source, odsSheet.Element, default)) {
            XElement? shape = item.Label == "Shape" && OdfTextTraversal.IsParagraph(item.Source)
                ? item.Source.Ancestors().TakeWhile(element => element != odsSheet.Element)
                    .FirstOrDefault(static element => element.Name.Namespace == OdfNamespaces.Draw && element.Name.LocalName is not ("text-box" or "image" or "a"))
                : null;
            if (shape == null) {
                // Comments become Excel comments; charts and formulas are reported as embedded objects.
                if (!item.Source.AncestorsAndSelf(OdfNamespaces.Office + "annotation").Any() && item.Label is not ("Chart" or "Formula")) omittedTexts++;
            } else if (texts.Count > 0 && texts[texts.Count - 1].Shape == shape) {
                texts[texts.Count - 1].Lines.Add(item.Text);
            } else {
                texts.Add((shape, item.Row, item.Column, new List<string> { item.Text }));
            }
        }
        foreach ((XElement shape, long row, long column, List<string> lines) in texts) {
            if (row >= options.MaxRows || column >= options.MaxColumns) {
                truncated = true;
                continue;
            }
            OfficeLength x = ReadPosition(shape, "x"), y = ReadPosition(shape, "y");
            var settings = new ExcelShapeOptions {
                TextBox = true, Text = string.Join("\n", lines), Name = (string?)shape.Attribute(OdfNamespaces.Draw + "name"),
                Width = ReadExtent(shape, "width"), Height = ReadExtent(shape, "height")
            };
            if (row >= 0) sheet.AddShape(checked((int)row + 1), checked((int)column + 1), settings);
            else sheet.AddShape(x, y, settings);
            shapes++;
        }

        XElement? master = OdfTextOutsideBlocks.FindMasterPage(source, odsSheet.Element);
        if (master == null) return;
        foreach (XElement story in master.Elements().Where(static element => element.Name.Namespace == OdfNamespaces.Style)) {
            ExcelSheetPageSetup setup = sheet.PageSetup;
            string kind = story.Name.LocalName;
            if (kind is not ("header" or "footer" or "header-first" or "footer-first" or "header-left" or "footer-left") ||
                !OdfBoolean.ReadCompatible((string?)story.Attribute(OdfNamespaces.Style + "display"), true)) continue;
            var sections = new[] { "region-left", "region-center", "region-right" }
                .Select(region => ReadHeaderFooter(story.Element(OdfNamespaces.Style + region))).ToArray();
            // A header without regions is centered.
            if (sections.All(static section => section.Length == 0)) sections[1] = ReadHeaderFooter(story);
            if (sections.All(static section => section.Length == 0)) continue;
            if (sections.Sum(static section => section.Length + 2) > MaximumHeaderFooterLength) {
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
            headers++;
        }
    }

    /// <summary>Reads the text formats that add words of their own. An empty code means that Excel cannot hold the format.</summary>
    private static IReadOnlyDictionary<string, string> ReadOdsTextFormats(OdsDocument source) {
        var formats = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach ((string part, string container) in new[] { ("content.xml", "automatic-styles"), ("styles.xml", "styles") })
            foreach (XElement style in source.GetExistingXml(part)?.Root?.Element(OdfNamespaces.Office + container)?
                .Elements(OdfNamespaces.Number + "text-style") ?? Enumerable.Empty<XElement>()) {
                string? name = (string?)style.Attribute(OdfNamespaces.Style + "name");
                if (name == null || formats.ContainsKey(name) || !style.Elements(OdfNamespaces.Number + "text").Any(static text => text.Value.Length > 0)) continue;
                formats.Add(name, OdsDataStyle.TryGetExcelTextFormatCode(style, out string code) ? code : string.Empty);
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

    private static OfficeLength? ReadLength(XElement shape, string name) =>
        OdfLength.ParseOfficeLength((string?)shape.Attribute(OdfNamespaces.Svg + name));

    /// <summary>Writes a header or footer region with the Excel codes for its page, date and name fields.</summary>
    private static string ReadHeaderFooter(XElement? region) {
        if (region == null) return string.Empty;
        return string.Join("\n", region.Elements().Where(OdfTextTraversal.IsParagraph).Select(paragraph => {
            int remaining = OdfTextCodec.MaximumDecodedCharacters;
            // The decoder changes only its copy of the text, so the markers never reach the document.
            string text = OdfTextCodec.Snapshot(paragraph, projectField: static (field, _) => field.Name.LocalName switch {
                "page-number" => "\u0001P",
                "page-count" => "\u0001N",
                "date" => "\u0001D",
                "time" => "\u0001T",
                _ => null
            }).ReadNodes(paragraph.Nodes(), ref remaining);
            foreach (XElement field in paragraph.Descendants(OdfNamespaces.Text + "sheet-name").Concat(paragraph.Descendants(OdfNamespaces.Text + "file-name"))) {
                if (field.Value.Length == 0) continue;
                int start = text.IndexOf(field.Value, StringComparison.Ordinal);
                if (start >= 0) text = text.Substring(0, start) + (field.Name.LocalName == "sheet-name" ? "\u0001A" : "\u0001F") + text.Substring(start + field.Value.Length);
            }
            return text.Replace("&", "&&").Replace('\u0001', '&');
        })).Trim();
    }
}
