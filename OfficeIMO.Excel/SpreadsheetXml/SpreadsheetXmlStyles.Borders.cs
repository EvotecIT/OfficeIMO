using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static partial class SpreadsheetXmlStyles {
    private static readonly string[] BorderChildOrder = {
        "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"
    };

    private static void ReadBorders(XElement source, OfficeXmlNode cell, OfficeXmlNode styles, SpreadsheetXmlContext context) {
        context.Inspect(source, new[] { "Border" }, Array.Empty<string>());
        OfficeXmlNode borders = styles.Child(Ns, "borders");
        OfficeXmlNode border = StyleAt(borders, "border", cell.UInt32Attribute("borderId") ?? 0).Clone();
        foreach (XElement item in source.Elements(Ss + "Border")) {
            context.Inspect(item, Array.Empty<string>(), new[] { "Position", "LineStyle", "Weight", "Color" });
            string position = Text(item, "Position") ?? throw new InvalidDataException("Missing border position.");
            OfficeXmlNode edge = GetOrAdd(border, position switch {
                "Left" => "left", "Right" => "right", "Top" => "top", "Bottom" => "bottom",
                "DiagonalLeft" or "DiagonalRight" => "diagonal",
                _ => throw new InvalidDataException("Invalid border position.")
            }, BorderChildOrder);
            if (position == "DiagonalLeft") border.SetBooleanAttribute("diagonalDown", true);
            if (position == "DiagonalRight") border.SetBooleanAttribute("diagonalUp", true);
            int weight = Nonnegative(Text(item, "Weight") ?? "1", 3);
            if (Text(item, "LineStyle") is string line) edge.SetAttribute("style", BorderStyle(line, weight));
            if (Text(item, "Color") is string color) GetOrAdd(edge, "color").SetAttribute("rgb", Color(color));
        }
        cell.SetUInt32Attribute("borderId", AppendUnique(borders, border));
        cell.SetBooleanAttribute("applyBorder", true);
    }

    private static string BorderStyle(string line, int weight) => line switch {
        "None" => "none",
        "Continuous" => weight == 0 ? "hair" : weight == 1 ? "thin" : weight == 2 ? "medium" : "thick",
        "Dash" => weight >= 2 ? "mediumDashed" : "dashed",
        "Dot" => "dotted",
        "DashDot" => weight >= 2 ? "mediumDashDot" : "dashDot",
        "DashDotDot" => weight >= 2 ? "mediumDashDotDot" : "dashDotDot",
        "Double" => "double", "SlantDashDot" => "slantDashDot",
        _ => throw new InvalidDataException("Invalid XML Spreadsheet border line style.")
    };

    private static XElement WriteBorders(OfficeXmlNode border, SpreadsheetXmlColors colors, SpreadsheetXmlContext context) {
        var result = new XElement(Ss + "Borders");
        Add(border.Child(Ns, "left"), "Left"); Add(border.Child(Ns, "right"), "Right"); Add(border.Child(Ns, "top"), "Top"); Add(border.Child(Ns, "bottom"), "Bottom");
        if (border.BooleanAttribute("diagonalDown") == true) Add(border.Child(Ns, "diagonal"), "DiagonalLeft");
        if (border.BooleanAttribute("diagonalUp") == true) Add(border.Child(Ns, "diagonal"), "DiagonalRight");
        if (border.Child(Ns, "start").Exists || border.Child(Ns, "end").Exists || border.Child(Ns, "vertical").Exists || border.Child(Ns, "horizontal").Exists)
            context.Omitted("logical or internal borders");
        return result;

        void Add(OfficeXmlNode edge, string position) {
            if (edge.Attribute("style") is not string style || style == "none") return;
            string line = style switch {
                "dashed" or "mediumDashed" => "Dash", "dotted" => "Dot", "dashDot" or "mediumDashDot" => "DashDot",
                "dashDotDot" or "mediumDashDotDot" => "DashDotDot", "double" => "Double", "slantDashDot" => "SlantDashDot", _ => "Continuous" };
            int weight = style == "hair" ? 0 : style == "thick" ? 3 : style.StartsWith("medium", StringComparison.Ordinal) ? 2 : 1;
            var item = new XElement(Ss + "Border", new XAttribute(Ss + "Position", position), new XAttribute(Ss + "LineStyle", line),
                new XAttribute(Ss + "Weight", weight.ToString(CultureInfo.InvariantCulture)));
            AddColor(item, "Color", edge.Child(Ns, "color"), colors, context); result.Add(item);
        }
    }
}
