using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static partial class SpreadsheetXmlStyles {
    private static readonly string[] FontChildOrder = {
        "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
        "sz", "color", "name", "family", "charset", "scheme"
    };
    private static readonly string[] PatternColorOrder = { "fgColor", "bgColor" };

    private static void ReadAppearance(XElement source, OfficeXmlNode cell, OfficeXmlNode styles, SpreadsheetXmlContext context) {
        if (source.Element(Ss + "Font") is XElement fontXml) {
            context.Inspect(fontXml, Array.Empty<string>(), new[] { "FontName", "Size", "Color", "Bold", "Italic", "Underline", "StrikeThrough", "VerticalAlign", (X + "CharSet").ToString(), (X + "Family").ToString() });
            OfficeXmlNode fonts = styles.Child(Ns, "fonts");
            OfficeXmlNode font = StyleAt(fonts, "font", cell.UInt32Attribute("fontId") ?? 0).Clone();
            if (Text(fontXml, "FontName") is string name) GetOrAdd(font, "name", FontChildOrder).SetAttribute("val", name);
            if (Text(fontXml, "Size") is string size) GetOrAdd(font, "sz", FontChildOrder).SetDoubleAttribute("val", Positive(size, 409));
            if (Text(fontXml, "Color") is string color) GetOrAdd(font, "color", FontChildOrder).SetAttribute("rgb", Color(color));
            if (Text(fontXml, "Bold") is string bold) GetOrAdd(font, "b", FontChildOrder).SetBooleanAttribute("val", Flag(bold));
            if (Text(fontXml, "Italic") is string italic) GetOrAdd(font, "i", FontChildOrder).SetBooleanAttribute("val", Flag(italic));
            if (Text(fontXml, "StrikeThrough") is string strike) GetOrAdd(font, "strike", FontChildOrder).SetBooleanAttribute("val", Flag(strike));
            if (Text(fontXml, "Underline") is string underline) GetOrAdd(font, "u", FontChildOrder).SetAttribute("val", underline switch {
                "None" => "none", "Single" => "single", "Double" => "double",
                "SingleAccounting" => "singleAccounting", "DoubleAccounting" => "doubleAccounting",
                _ => throw new InvalidDataException("Invalid font underline.")
            });
            if (Text(fontXml, "VerticalAlign") is string vertical) GetOrAdd(font, "vertAlign", FontChildOrder).SetAttribute("val", vertical switch {
                "Subscript" => "subscript", "Superscript" => "superscript", "None" => "baseline",
                _ => throw new InvalidDataException("Invalid font vertical alignment.")
            });
            if ((string?)fontXml.Attribute(X + "CharSet") is string charset)
                GetOrAdd(font, "charset", FontChildOrder).SetInt32Attribute("val", int.Parse(charset, CultureInfo.InvariantCulture));
            if ((string?)fontXml.Attribute(X + "Family") is string family)
                GetOrAdd(font, "family", FontChildOrder).SetInt32Attribute("val", family switch {
                    "Roman" => 1, "Swiss" => 2, "Modern" => 3, "Script" => 4, "Decorative" => 5, "Automatic" => 0,
                    _ => throw new InvalidDataException("Invalid font family classification.")
                });
            cell.SetUInt32Attribute("fontId", AppendUnique(fonts, font));
            cell.SetBooleanAttribute("applyFont", true);
        }

        if (source.Element(Ss + "Interior") is XElement interior) {
            context.Inspect(interior, Array.Empty<string>(), new[] { "Color", "Pattern", "PatternColor" });
            OfficeXmlNode fills = styles.Child(Ns, "fills");
            OfficeXmlNode fill = StyleAt(fills, "fill", cell.UInt32Attribute("fillId") ?? 0).Clone();
            OfficeXmlNode pattern = GetOrAdd(fill, "patternFill");
            if (Text(interior, "Pattern") is string name) pattern.SetAttribute("patternType", Pattern(name));
            else if (pattern.Attribute("patternType") == null) pattern.SetAttribute("patternType", "none");
            if (Text(interior, "Color") is string foreground) GetOrAdd(pattern, "fgColor", PatternColorOrder).SetAttribute("rgb", Color(foreground));
            if (Text(interior, "PatternColor") is string background) GetOrAdd(pattern, "bgColor", PatternColorOrder).SetAttribute("rgb", Color(background));
            cell.SetUInt32Attribute("fillId", AppendUnique(fills, fill));
            cell.SetBooleanAttribute("applyFill", true);
        }

        if (source.Element(Ss + "Alignment") is XElement alignment) {
            context.Inspect(alignment, Array.Empty<string>(), new[] { "Horizontal", "Vertical", "WrapText", "ShrinkToFit", "Indent", "Rotate", "VerticalText", "ReadingOrder" });
            OfficeXmlNode value = cell.Child(Ns, "alignment");
            if (value.IsNone) value = cell.InsertBefore(cell.CreateElement(Ns, "alignment"), cell.Child(Ns, "protection"));
            if (Text(alignment, "Horizontal") is string horizontal) value.SetAttribute("horizontal", horizontal switch {
                "Automatic" => "general", "Left" => "left", "Center" => "center", "Right" => "right",
                "Fill" => "fill", "Justify" => "justify", "CenterAcrossSelection" => "centerContinuous", "Distributed" => "distributed",
                _ => throw new InvalidDataException("Invalid horizontal alignment.")
            });
            if (Text(alignment, "Vertical") is string vertical) value.SetAttribute("vertical", vertical switch {
                "Top" => "top", "Center" => "center", "Bottom" => "bottom", "Justify" => "justify", "Distributed" => "distributed",
                _ => throw new InvalidDataException("Invalid vertical alignment.")
            });
            if (Text(alignment, "WrapText") is string wrap) value.SetBooleanAttribute("wrapText", Flag(wrap));
            if (Text(alignment, "ShrinkToFit") is string shrink) value.SetBooleanAttribute("shrinkToFit", Flag(shrink));
            if (Text(alignment, "Indent") is string indent) value.SetInt32Attribute("indent", Nonnegative(indent, 250));
            if (Text(alignment, "Rotate") is string rotate) {
                if (!int.TryParse(rotate, NumberStyles.Integer, CultureInfo.InvariantCulture, out int degrees) || degrees < -90 || degrees > 90)
                    throw new InvalidDataException("Invalid text rotation.");
                value.SetInt32Attribute("textRotation", degrees < 0 ? 90 - degrees : degrees);
            }
            if (Text(alignment, "VerticalText") is string stacked && Flag(stacked)) value.SetInt32Attribute("textRotation", 255);
            if (Text(alignment, "ReadingOrder") is string order)
                value.SetInt32Attribute("readingOrder", order switch {
                    "Context" => 0, "LeftToRight" => 1, "RightToLeft" => 2, _ => throw new InvalidDataException("Invalid reading order.")
                });
            cell.SetBooleanAttribute("applyAlignment", true);
        }
        if (source.Element(Ss + "Protection") is XElement protection) {
            context.Inspect(protection, Array.Empty<string>(), new[] { "Protected", (X + "HideFormula").ToString() });
            OfficeXmlNode value = GetOrAdd(cell, "protection");
            if (Text(protection, "Protected") is string locked) value.SetBooleanAttribute("locked", Flag(locked));
            if ((string?)protection.Attribute(X + "HideFormula") is string hidden) value.SetBooleanAttribute("hidden", Flag(hidden));
            cell.SetBooleanAttribute("applyProtection", true);
        }
        if (source.Element(Ss + "Borders") is XElement borders) ReadBorders(borders, cell, styles, context);
    }

    private static string? Text(XElement element, string name) => (string?)element.Attribute(Ss + name);
    private static bool Flag(string text) => text switch { "1" or "true" => true, "0" or "false" => false, _ => throw new InvalidDataException("Invalid XML Spreadsheet Boolean attribute.") };
    private static double Positive(string text, double maximum) => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
        && !double.IsInfinity(value) && value > 0 && value <= maximum ? value : throw new InvalidDataException("Invalid XML Spreadsheet dimension.");
    private static int Nonnegative(string text, int maximum) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value)
        && value >= 0 && value <= maximum ? value : throw new InvalidDataException("Invalid XML Spreadsheet integer attribute.");
    private static string Color(string text) => text.Length == 7 && text[0] == '#' && uint.TryParse(text.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _)
        ? "FF" + text.Substring(1).ToUpperInvariant() : throw new InvalidDataException("Invalid XML Spreadsheet RGB color.");
    private static string Pattern(string name) => name switch {
        "None" => "none", "Solid" => "solid", "Gray75" => "darkGray", "Gray50" => "mediumGray",
        "Gray25" => "lightGray", "Gray125" => "gray125", "Gray0625" => "gray0625",
        "HorzStripe" => "darkHorizontal", "VertStripe" => "darkVertical", "ReverseDiagStripe" => "darkDown",
        "DiagStripe" => "darkUp", "DiagCross" => "darkGrid", "ThickDiagCross" => "darkTrellis",
        "ThinHorzStripe" => "lightHorizontal", "ThinVertStripe" => "lightVertical", "ThinReverseDiagStripe" => "lightDown",
        "ThinDiagStripe" => "lightUp", "ThinHorzCross" => "lightGrid", "ThinDiagCross" => "lightTrellis",
        _ => throw new InvalidDataException("Invalid XML Spreadsheet fill pattern.") };
}
