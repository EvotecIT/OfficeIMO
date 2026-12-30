using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Converts XML point dimensions through the shared workbook-font geometry owner.</summary>
internal static class SpreadsheetXmlGeometry {
    internal static uint?[] ReadColumns(XElement table, ExcelSheet sheet, OfficeXmlNode stylesheet, IReadOnlyDictionary<string, uint> styles, SpreadsheetXmlContext context) {
        var result = new uint?[257];
        const int ns = OfficeXmlNamespaces.SpreadsheetML;
        OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
        OfficeXmlNode format = worksheet.Child(ns, "sheetFormatPr");
        if (format.IsNone) {
            format = ExcelSheet.InsertWorksheetElement(worksheet, "sheetFormatPr");
            format.SetDoubleAttribute("defaultRowHeight", 15);
        }
        bool hasWidths = table.Attribute(Ss + "DefaultColumnWidth") != null || table.Elements(Ss + "Column").Any(item => item.Attribute(Ss + "Width") != null);
        double digit = hasWidths ? DigitWidth(stylesheet, context) : 7;
        // A sheet without point widths keeps Excel's default column width, read with a seven-pixel digit.
        if (!hasWidths) context.ResolvedDigitWidth ??= digit;
        if (table.Attribute(Ss + "DefaultColumnWidth") is XAttribute width) format.SetDoubleAttribute("defaultColWidth", Width(width.Value, digit));
        if (table.Attribute(Ss + "DefaultRowHeight") is XAttribute height) format.SetDoubleAttribute("defaultRowHeight", Dimension(height.Value, 409));
        OfficeXmlNode columns = default;
        int previous = 0;
        foreach (XElement source in table.Elements(Ss + "Column")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            context.Inspect(source, Array.Empty<string>(), new[] { "Index", "Span", "Width", "AutoFitWidth", "Hidden", "StyleID" });
            int start = Index(source, "Index", previous + 1, 256);
            int span = (string?)source.Attribute(Ss + "Span") is string spanText && int.TryParse(spanText, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed) ? parsed : source.Attribute(Ss + "Span") == null ? 0 : -1;
            if (span < 0 || span > 255 || start <= previous) throw new InvalidDataException("Invalid XML Spreadsheet column span or order.");
            int end = start + span; Coordinate(1, end); previous = end;
            if (columns.IsNone) columns = ExcelSheet.InsertWorksheetElement(worksheet, "cols");
            OfficeXmlNode column = columns.CreateElement(ns, "col");
            column.SetUInt32Attribute("min", (uint)start);
            column.SetUInt32Attribute("max", (uint)end);
            if (source.Attribute(Ss + "Width") is XAttribute size) {
                column.SetDoubleAttribute("width", Width(size.Value, digit));
                column.SetBooleanAttribute("customWidth", true);
            }
            if (source.Attribute(Ss + "Hidden") is XAttribute hidden) column.SetBooleanAttribute("hidden", Flag(hidden.Value));
            if (source.Attribute(Ss + "StyleID") is XAttribute style) {
                if (!styles.TryGetValue(style.Value, out uint id)) throw new InvalidDataException("Unknown column style.");
                column.SetUInt32Attribute("style", id);
                for (int index = start; index <= end; index++) result[index] = id;
            }
            columns.Append(column);
        }
        return result;
    }

    internal static void WriteColumns(XmlWriter writer, OfficeXmlNode worksheet, OfficeXmlNode stylesheet,
        int styleCount, SpreadsheetXmlContext context) {
        const int ns = OfficeXmlNamespaces.SpreadsheetML;
        OfficeXmlNode format = worksheet.Child(ns, "sheetFormatPr");
        List<OfficeXmlNode> columns = worksheet.Child(ns, "cols").Children(ns, "col").ToList();
        double digit = format.Exists || columns.Any(item => item.Attribute("width") != null) ? DigitWidth(stylesheet, context) : 7D;
        double? defaultWidth = format.DoubleAttribute("defaultColWidth");
        uint? baseWidth = format.UInt32Attribute("baseColWidth");
        if (format.Exists) {
            if (format.DoubleAttribute("defaultRowHeight") is double rowHeight) Attribute(writer, "DefaultRowHeight", rowHeight);
            Attribute(writer, "DefaultColumnWidth", defaultWidth == 0
                ? 0 : ExcelColumnGeometry.GetWidthPixels(null, defaultWidth, baseWidth, digit) * 72D / 96D);
        }
        uint previous = 0;
        foreach (OfficeXmlNode column in columns) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            uint start = column.UInt32Attribute("min") ?? 0, end = column.UInt32Attribute("max") ?? 0;
            if (start < 1 || end < start || end > ExcelA1.MaxColumns || start <= previous) throw new InvalidDataException("XML Spreadsheet requires ordered nonoverlapping columns within 256.");
            previous = end;
            if (end > 256) { context.Omitted("column formatting beyond XML Spreadsheet column 256"); if (start > 256) continue; end = 256; }
            writer.WriteStartElement("Column", Ss.NamespaceName);
            Attribute(writer, "Index", start);
            if (end > start) Attribute(writer, "Span", end - start);
            if (column.DoubleAttribute("width") is double width && (width != 0 || column.BooleanAttribute("customWidth") == true))
                Attribute(writer, "Width", width == 0 ? 0 : ExcelColumnGeometry.GetWidthPixels(width, defaultWidth, baseWidth, digit) * 72D / 96D);
            if (column.BooleanAttribute("hidden") == true) Attribute(writer, "Hidden", 1);
            if (column.UInt32Attribute("style") is uint style) {
                if (style >= styleCount) throw new InvalidDataException("Invalid column style.");
                writer.WriteAttributeString("ss", "StyleID", Ss.NamespaceName, SpreadsheetXmlStyles.StyleId(style));
            }
            if (column.UInt32Attribute("outlineLevel") > 0 || column.BooleanAttribute("collapsed") == true) context.Omitted("column outlining");
            writer.WriteEndElement();
        }
    }

    private static double DigitWidth(OfficeXmlNode stylesheet, SpreadsheetXmlContext context) {
        if (context.Options.DefaultFontMaximumDigitWidth is OfficeLength measured) return (context.ResolvedDigitWidth = measured.ToPixels()).Value;
        // A workbook read from XML Spreadsheet 2003 writes its point widths back with the digit width it was read with,
        // so the points round-trip exactly and the conversion is not an approximation.
        if (context.Options.RoundTripDigitWidth is double roundTrip) return (context.ResolvedDigitWidth = roundTrip).Value;
        double digit = ExcelColumnGeometry.GetMaximumDigitWidth(stylesheet, out bool resolved);
        context.ResolvedDigitWidth = digit;
        if (!resolved) context.Approximate($"Default font metrics are unavailable; column point conversion uses a digit width of {digit.ToString(System.Globalization.CultureInfo.InvariantCulture)} pixels at 96 DPI.");
        else context.Approximate("Column point conversion uses whole-pixel default-font metrics at 96 DPI. Native Excel can rasterize the font at a different window DPI, so physical column widths can differ.");
        return digit;
    }

    internal static double Dimension(string text, double maximum) => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
        && !double.IsInfinity(value) && !double.IsNaN(value) && value >= 0 && value <= maximum ? value : throw new InvalidDataException("Invalid XML Spreadsheet dimension.");
    private static double Width(string text, double digit) {
        double points = Dimension(text, 65535);
        double width = ExcelColumnGeometry.ToStoredWidth(points * 96d / 72d, digit);
        return width <= 255 ? width : throw new InvalidDataException("Column width exceeds the Open XML limit for this workbook font.");
    }
    internal static bool Flag(string text) => text switch { "1" or "true" or "True" => true, "0" or "false" or "False" => false, _ => throw new InvalidDataException("Invalid XML Spreadsheet Boolean.") };
    private static void Attribute(XmlWriter writer, string name, double value) => writer.WriteAttributeString("ss", name, Ss.NamespaceName, OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture));
}
