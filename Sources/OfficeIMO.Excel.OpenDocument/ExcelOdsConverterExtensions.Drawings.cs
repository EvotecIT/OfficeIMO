using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Places the pictures of a sheet at the cell or position they have in the ODS file.</summary>
    private static void ConvertOdsPictures(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, OdsExcelExportOptions options, ref int converted, ref int omitted, ref bool truncated) {
        Dictionary<XElement, (long Row, long Column)>? cells = null;
        foreach (XElement frame in odsSheet.Element.Descendants(OdfNamespaces.Draw + "frame")) {
            // The picture of a chart or an embedded object is a copy for applications that cannot draw it.
            if (frame.Elements().Any(static element => element.Name.Namespace == OdfNamespaces.Draw && element.Name.LocalName is "object" or "object-ole" or "text-box" or "plugin")) continue;
            if (frame.Element(OdfNamespaces.Draw + "image") is not { } picture) continue;
            string path = (string?)picture.Attribute(OdfNamespaces.XLink + "href") ?? string.Empty;
            OfficeLength? width = ReadExtent(frame, "width"), height = ReadExtent(frame, "height");
            // Linked pictures stay unread, and turned or grouped ones have no simple place in a sheet.
            if (path.Length == 0 || !source.Package.ContainsEntry(path.StartsWith("./", StringComparison.Ordinal) ? path.Substring(2) : path) || width == null || height == null ||
                frame.Attribute(OdfNamespaces.Draw + "transform") != null || frame.Parent!.Name == OdfNamespaces.Draw + "g") {
                omitted++;
                continue;
            }
            byte[] bytes = source.GetPackageEntryBytes(path);
            if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out _)) {
                omitted++;
                continue;
            }
            OfficeLength x = ReadPosition(frame, "x"), y = ReadPosition(frame, "y");
            var settings = new ExcelImageOptions {
                Width = width, Height = height, LockAspectRatio = false, Deduplicate = true, Name = (string?)frame.Attribute(OdfNamespaces.Draw + "name"),
                AltText = (string?)frame.Element(OdfNamespaces.Svg + "desc"), AltTextTitle = (string?)frame.Element(OdfNamespaces.Svg + "title")
            };
            XElement? cell = frame.Ancestors().TakeWhile(element => element != odsSheet.Element)
                .FirstOrDefault(static element => element.Name == OdfNamespaces.Table + "table-cell" || element.Name == OdfNamespaces.Table + "covered-table-cell");
            try {
                if (cell == null) {
                    sheet.AddImage(x, y, bytes, settings);
                } else {
                    cells ??= FindCellsWithPictures(odsSheet);
                    if (!cells.TryGetValue(cell, out (long Row, long Column) place) || place.Row >= options.MaxRows || place.Column >= options.MaxColumns) {
                        truncated = true;
                        continue;
                    }
                    (settings.OffsetX, settings.OffsetY) = (x, y);
                    sheet.AddImage((int)place.Row + 1, (int)place.Column + 1, bytes, settings);
                }
                converted++;
            } catch (Exception exception) when (exception is NotSupportedException or ArgumentException or InvalidDataException) {
                omitted++;
            }
        }
    }

    private static Dictionary<XElement, (long Row, long Column)> FindCellsWithPictures(OdsSheet sheet) {
        var places = new Dictionary<XElement, (long, long)>();
        foreach (OdsRowRun row in sheet.RowRuns)
            foreach (OdsCellRun cell in row.CellRuns)
                if (cell.Element.HasElements && !places.ContainsKey(cell.Element) && cell.Element.Descendants(OdfNamespaces.Draw + "image").Any())
                    places.Add(cell.Element, (row.StartRow, cell.StartColumn));
        return places;
    }

    /// <summary>Gives a text box the fill, outline, alignment and text formatting of its ODS shape.</summary>
    private static void ApplyShapeAppearance(OdsDocument source, XElement shape, IReadOnlyList<(XElement? Paragraph, string Text)> lines, ExcelShapeOptions settings) {
        try {
            if (OdgPage.ReadDrawnShape(source, shape)?.Parts.FirstOrDefault() is { } drawn) {
                if (drawn.FillColor is { } fill) settings.Fill = drawn.FillOpacity is < 1D and var opacity ? OfficeColor.FromRgba(fill.R, fill.G, fill.B, (byte)Math.Round(opacity * 255D)) : fill;
                if (drawn.StrokeColor is { } stroke) {
                    settings.StrokeColor = stroke;
                    settings.StrokeWidth = OfficeLength.Points(Math.Min(1584D, Math.Max(0.01D, drawn.StrokeWidth)));
                    settings.StrokeDashStyle = drawn.StrokeDashStyle;
                }
            }
            var runs = new List<ExcelRichTextRun>();
            foreach ((XElement? paragraph, string text) in lines) {
                if (runs.Count > 0) runs[runs.Count - 1].Text += "\n";
                XElement basis = paragraph ?? shape;
                if (paragraph == null || OdfTextCodec.Read(paragraph) != text) {
                    runs.Add(CreateTextRun(text, OdfTextStyleResolver.Resolve(source.Styles, basis, shape).ToList()));
                    continue;
                }
                OdfTextCodec.TextSnapshot decoded = OdfTextCodec.Snapshot(paragraph);
                int remaining = OdfTextCodec.MaximumDecodedCharacters;
                foreach ((XElement owner, XNode node) in EnumerateTextNodes(paragraph)) {
                    string part = decoded.ReadNodes(new[] { node }, ref remaining);
                    if (part.Length > 0) runs.Add(CreateTextRun(part, OdfTextStyleResolver.Resolve(source.Styles, owner, shape).ToList()));
                }
            }
            if (string.Concat(runs.Select(static run => run.Text)) == settings.Text) settings.TextRuns = runs;
            List<OdfStyle> first = OdfTextStyleResolver.Resolve(source.Styles, lines.Select(static line => line.Paragraph).FirstOrDefault(static item => item != null) ?? shape, shape).ToList();
            settings.TextAlignment = first.Select(static style => style.TextAlign).FirstOrDefault(static align => align != null) switch {
                "center" => OfficeAlignment.Center,
                "right" or "end" => OfficeAlignment.Right,
                "justify" => OfficeAlignment.Justify,
                _ => OfficeAlignment.Left
            };
            settings.TextVerticalAlignment = first.Select(static style => (string?)style.Element.Element(OdfNamespaces.Style + "graphic-properties")?
                .Attribute(OdfNamespaces.Draw + "textarea-vertical-align")).FirstOrDefault(static align => align != null) switch {
                "middle" => OfficeTextVerticalAlignment.Center,
                "bottom" => OfficeTextVerticalAlignment.Bottom,
                _ => OfficeTextVerticalAlignment.Top
            };
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or OverflowException) {
            // The text stays, with whatever formatting could be read before.
        }
    }

    private static IEnumerable<(XElement Owner, XNode Node)> EnumerateTextNodes(XElement parent) {
        foreach (XNode node in parent.Nodes()) {
            if (node is XElement element && (element.Name == OdfNamespaces.Text + "span" || element.Name == OdfNamespaces.Text + "a"))
                foreach ((XElement, XNode) item in EnumerateTextNodes(element)) yield return item;
            else yield return (parent, node);
        }
    }

    /// <summary>Creates a text run from the styles that apply to it, nearest first.</summary>
    private static ExcelRichTextRun CreateTextRun(string text, IReadOnlyList<OdfStyle> styles, OdsCellRun? cell = null) {
        T? Own<T>(Func<OdfStyle, T?> read) where T : struct => styles.Select(read).FirstOrDefault(static value => value.HasValue);
        double size = cell == null ? 12D : 10D;
        if (cell?.FontSizeValue is { } basis && basis.TryToPoints(out double points)) size = points;
        try {
            (double? stated, double factor) = OdfTextStyleResolver.ResolveFontSizeBasis(styles);
            size = (stated ?? size) * factor;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException) {
            // An unreadable size leaves the one of the cell.
        }
        var run = new ExcelRichTextRun(text) {
            Bold = Own(static style => style.Bold) ?? cell?.Bold == true,
            Italic = Own(static style => style.Italic) ?? cell?.Italic == true,
            Strikethrough = Own(static style => style.Strikethrough) ?? cell?.Strikethrough == true,
            Baseline = Own(static style => style.Baseline) ?? cell?.Baseline,
            Color = Own(static style => style.Color) ?? cell?.Color,
            FontFamily = OdfFontFamilySyntax.TryParse(styles.Select(static style => style.FontFamily).FirstOrDefault(static value => value != null) ?? cell?.FontFamily,
                out OdfFontFamilySyntax? syntax) ? syntax!.PrimaryFamily : null
        };
        if (Own(static style => style.Underline) ?? cell?.Underline == true) run.UnderlineStyle =
            (Own(static style => style.NativeUnderlineType) ?? cell?.NativeUnderlineType) == OdfTextDecorationType.Double ? OfficeTextDecorationStyle.Double : OfficeTextDecorationStyle.Single;
        if (size is >= 1D and <= 409D) run.FontSize = OfficeLength.Points(size);
        return run;
    }
}
