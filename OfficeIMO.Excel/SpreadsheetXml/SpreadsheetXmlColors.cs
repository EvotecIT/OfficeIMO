using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Resolves SpreadsheetML colors against the exported workbook's theme and indexed palette.</summary>
internal sealed class SpreadsheetXmlColors {
    private readonly OfficeXmlNode _scheme;
    private readonly List<OfficeXmlNode> _palette;

    internal SpreadsheetXmlColors(OfficeXmlNode stylesheet, OfficeXmlNode scheme) {
        const int ns = OfficeXmlNamespaces.SpreadsheetML;
        _scheme = scheme;
        _palette = stylesheet.Child(ns, "colors").Child(ns, "indexedColors").Children(ns, "rgbColor").ToList();
    }

    internal static string? IndexedColor(uint index) => ExcelThemeColorResolver.ResolveDefaultIndexedColor(index);

    internal string? Resolve(OfficeXmlNode color) {
        string? argb = ExcelThemeColorResolver.NormalizeArgb(color.Attribute("rgb"));
        double? tint = color.DoubleAttribute("tint");
        if (argb == null && color.UInt32Attribute("theme") is uint theme) {
            argb = ExcelThemeColorResolver.ResolveTheme(theme, null, _scheme);
        }
        if (argb == null && color.UInt32Attribute("indexed") is uint index) {
            if (index < _palette.Count) argb = ExcelThemeColorResolver.NormalizeArgb(_palette[(int)index].Attribute("rgb"));
            argb ??= IndexedColor(index);
        }
        return argb != null && tint is double amount && Math.Abs(amount) > double.Epsilon
            ? ExcelThemeColorResolver.ApplySpreadsheetTint(argb, amount)
            : argb;
    }
}
