using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static partial class SpreadsheetXmlStyles {
    private const int Ns = OfficeXmlNamespaces.SpreadsheetML;

    internal static IReadOnlyList<XElement> Export(OfficeXmlNode source, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        if (source.IsNone) {
            byte[] markup = System.Text.Encoding.UTF8.GetBytes(ExcelDocument.CreatedStylesXml(theme: null));
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            source = new OfficeXmlNode(tree, tree.Root);
        }
        foreach (var child in source.Children())
            if ((child.NamespaceId != Ns || child.LocalName is not ("fonts" or "fills" or "borders" or "cellStyleXfs" or "cellXfs" or "numFmts" or "cellStyles"))
                && child.FirstChild.Exists)
                context.Omitted("stylesheet " + child.LocalName);
        if (source.Child(Ns, "cellStyles").Children(Ns, "cellStyle").ToList().Any(item => item.UInt32Attribute("builtinId") != 0)) context.Omitted("named cell-style identity");
        var formats = source.Child(Ns, "numFmts").Children(Ns, "numFmt").ToList().ToDictionary(
            item => item.UInt32Attribute("numFmtId") ?? throw new InvalidDataException("Number format has no ID."),
            item => item.Attribute("formatCode") ?? throw new InvalidDataException("Number format has no code."));
        OfficeXmlNode[] fonts = source.Child(Ns, "fonts").Children(Ns, "font").ToList().ToArray();
        OfficeXmlNode[] fills = source.Child(Ns, "fills").Children(Ns, "fill").ToList().ToArray();
        OfficeXmlNode[] borders = source.Child(Ns, "borders").Children(Ns, "border").ToList().ToArray();
        var result = new List<XElement> { new XElement(Ss + "Style", new XAttribute(Ss + "ID", "Default"), WriteFont(fonts.First(), colors, context)) };
        int styleIndex = 0;
        foreach (OfficeXmlNode cell in source.Child(Ns, "cellXfs").Children(Ns, "xf")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            if (result.Count >= context.Options.MaxStyles) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxStyles", context.Options.MaxStyles, message: "Workbook exceeds MaxStyles.");
            var style = new XElement(Ss + "Style", new XAttribute(Ss + "ID", StyleId((uint)styleIndex++)));
            uint fontId = ReadStyleReference(cell, "fontId");
            if (fontId >= fonts.Length) throw new InvalidDataException("Invalid cell font index.");
            style.Add(WriteFont(fonts[fontId], colors, context));
            uint fillId = ReadStyleReference(cell, "fillId");
            if (fillId >= fills.Length) throw new InvalidDataException("Invalid cell fill index.");
            OfficeXmlNode fill = fills[fillId];
            if (fill.Child(Ns, "gradientFill").Exists) context.Omitted("gradient fills");
            if (fill.Child(Ns, "patternFill") is { Exists: true } pattern) {
                var interior = new XElement(Ss + "Interior", new XAttribute(Ss + "Pattern", PatternName(pattern.Attribute("patternType"))));
                AddColor(interior, "Color", pattern.Child(Ns, "fgColor"), colors, context);
                AddColor(interior, "PatternColor", pattern.Child(Ns, "bgColor"), colors, context);
                style.Add(interior);
            }
            uint borderId = ReadStyleReference(cell, "borderId");
            if (borderId >= borders.Length) throw new InvalidDataException("Invalid cell border index.");
            style.Add(WriteBorders(borders[borderId], colors, context));
            uint number = ReadStyleReference(cell, "numFmtId");
            string? code = formats.TryGetValue(number, out string? custom) ? custom : ExcelBuiltInNumberFormats.GetCode(number);
            if (code == null) { context.Omitted("unmapped built-in number format " + number); code = "General"; }
            style.Add(new XElement(Ss + "NumberFormat", new XAttribute(Ss + "Format", code)));
            if (cell.Child(Ns, "alignment") is { Exists: true } alignment) style.Add(WriteAlignment(alignment));
            if (cell.Child(Ns, "protection") is { Exists: true } protection) style.Add(new XElement(Ss + "Protection",
                new XAttribute(Ss + "Protected", protection.BooleanAttribute("locked") == false ? "0" : "1"), new XAttribute(X + "HideFormula", protection.BooleanAttribute("hidden") == true ? "1" : "0")));
            if ((ReadStyleReference(cell, "xfId")) != 0) context.Omitted("named base-style identity");
            result.Add(style);
        }
        return result;
    }

    private static uint ReadStyleReference(OfficeXmlNode cellFormat, string attribute) {
        if (cellFormat.Attribute(attribute) == null) return 0;
        return cellFormat.UInt32Attribute(attribute) ?? throw new InvalidDataException("Invalid cell format " + attribute + ".");
    }

    private static XElement WriteFont(OfficeXmlNode font, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        var result = new XElement(Ss + "Font");
        if (font.Child(Ns, "name").Attribute("val") is string name) result.Add(new XAttribute(Ss + "FontName", name));
        if (font.Child(Ns, "sz").DoubleAttribute("val") is double size) result.Add(new XAttribute(Ss + "Size", OfficeIMO.Core.Internal.OfficeRoundTripText.Format(size, CultureInfo.InvariantCulture)));
        result.Add(new XAttribute(Ss + "Bold", FontEnabled(font.Child(Ns, "b")) ? "1" : "0"),
            new XAttribute(Ss + "Italic", FontEnabled(font.Child(Ns, "i")) ? "1" : "0"),
            new XAttribute(Ss + "StrikeThrough", FontEnabled(font.Child(Ns, "strike")) ? "1" : "0"));
        if (font.Child(Ns, "u").Attribute("val") is { } underline) result.Add(new XAttribute(Ss + "Underline", underline switch {
            "single" => "Single", "double" => "Double", "singleAccounting" => "SingleAccounting", "doubleAccounting" => "DoubleAccounting", _ => "None" }));
        else if (font.Child(Ns, "u").Exists) result.Add(new XAttribute(Ss + "Underline", "Single"));
        if (font.Child(Ns, "vertAlign").Attribute("val") is { } vertical) result.Add(new XAttribute(Ss + "VerticalAlign", vertical switch {
            "superscript" => "Superscript", "subscript" => "Subscript", _ => "None" }));
        OfficeXmlNode color = font.Child(Ns, "color");
        AddColor(result, "Color", color, colors, context);
        string? fontRgb = colors.Resolve(color);
        if (fontRgb != null && !Enumerable.Range(0, 64).Any(index => SpreadsheetXmlColors.IndexedColor((uint)index) == fontRgb))
            context.Approximate("Native Excel XML import may quantize font colors outside its legacy indexed palette; the XML retains the requested RGB.");
        if (font.Child(Ns, "family").Int32Attribute("val") is int family) result.Add(new XAttribute(X + "Family", family switch { 1 => "Roman", 2 => "Swiss", 3 => "Modern", 4 => "Script", 5 => "Decorative", _ => "Automatic" }));
        if (font.Child(Ns, "charset").Int32Attribute("val") is int charset) result.Add(new XAttribute(X + "CharSet", charset));
        if (font.Child(Ns, "outline").Exists || font.Child(Ns, "shadow").Exists || font.Child(Ns, "condense").Exists || font.Child(Ns, "extend").Exists) context.Omitted("font effects");
        return result;
    }

    private static XElement WriteAlignment(OfficeXmlNode value) {
        var result = new XElement(Ss + "Alignment");
        if (value.Attribute("horizontal") is { } horizontal) result.Add(new XAttribute(Ss + "Horizontal", horizontal switch {
            "left" => "Left", "center" => "Center", "right" => "Right", "fill" => "Fill", "justify" => "Justify",
            "centerContinuous" => "CenterAcrossSelection", "distributed" => "Distributed", _ => "Automatic" }));
        if (value.Attribute("vertical") is { } vertical) result.Add(new XAttribute(Ss + "Vertical", vertical switch {
            "top" => "Top", "center" => "Center", "justify" => "Justify", "distributed" => "Distributed", _ => "Bottom" }));
        if (value.BooleanAttribute("wrapText") is bool wrapText) result.Add(new XAttribute(Ss + "WrapText", wrapText ? "1" : "0"));
        if (value.BooleanAttribute("shrinkToFit") is bool shrinkToFit) result.Add(new XAttribute(Ss + "ShrinkToFit", shrinkToFit ? "1" : "0"));
        if (value.UInt32Attribute("indent") is uint indent) result.Add(new XAttribute(Ss + "Indent", indent));
        if (value.Int32Attribute("textRotation") is int rotation)
            result.Add(rotation == 255 ? new XAttribute(Ss + "VerticalText", "1") : new XAttribute(Ss + "Rotate", rotation > 90 ? 90 - rotation : rotation));
        if (value.UInt32Attribute("readingOrder") is uint order)
            result.Add(new XAttribute(Ss + "ReadingOrder", order == 1 ? "LeftToRight" : order == 2 ? "RightToLeft" : "Context"));
        return result;
    }

    private static void AddColor(XElement target, string name, OfficeXmlNode color, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        if (color.IsNone || color.BooleanAttribute("auto") == true) return;
        string? rgb = colors.Resolve(color);
        if (rgb == null) { context.Omitted("unresolved style color"); return; }
        target.Add(new XAttribute(Ss + name, "#" + rgb.Substring(rgb.Length - 6)));
        if (color.Attribute("theme") != null || color.Attribute("tint") != null) context.Omitted("theme color binding (resolved RGB retained)");
    }

    internal static bool FontEnabled(OfficeXmlNode property) => property.Exists && (property.BooleanAttribute("val") ?? true);

    private static string PatternName(string? pattern) => pattern switch {
        "solid" => "Solid", "darkGray" => "Gray75", "mediumGray" => "Gray50", "lightGray" => "Gray25", "gray125" => "Gray125", "gray0625" => "Gray0625",
        "darkHorizontal" => "HorzStripe", "darkVertical" => "VertStripe", "darkDown" => "ReverseDiagStripe", "darkUp" => "DiagStripe",
        "darkGrid" => "DiagCross", "darkTrellis" => "ThickDiagCross", "lightHorizontal" => "ThinHorzStripe", "lightVertical" => "ThinVertStripe",
        "lightDown" => "ThinReverseDiagStripe", "lightUp" => "ThinDiagStripe", "lightGrid" => "ThinHorzCross", "lightTrellis" => "ThinDiagCross", _ => "None" };
}
