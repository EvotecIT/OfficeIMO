using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Turns rich cell text into RichStr formatting runs and the extra BrtFont records those runs reference.</summary>
internal sealed class XlsbRichTextFontTable {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private static readonly string[] RunFontProperties = {
        "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign"
    };
    private readonly List<OfficeXmlNode> _baseFonts;
    private readonly List<OfficeXmlNode> _cellFormats;
    private readonly Dictionary<string, ushort> _fontIndexes = new(StringComparer.Ordinal);
    private readonly List<OfficeXmlNode> _addedFonts = new();

    internal XlsbRichTextFontTable(OfficeXmlNode stylesheet, XlsbCellTextRuns textRuns) {
        _baseFonts = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "fonts"), "font").ToList();
        _cellFormats = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "cellXfs"), "xf").ToList();
        TextRuns = textRuns;
        for (int index = 0; index < _baseFonts.Count && index <= ushort.MaxValue; index++) {
            string key = FontKey(_baseFonts[index]);
            if (!_fontIndexes.ContainsKey(key)) _fontIndexes.Add(key, (ushort)index);
        }
    }

    /// <summary>The shared-string snapshot the runs are read from.</summary>
    internal XlsbCellTextRuns TextRuns { get; }

    /// <summary>Fonts that rich runs need beyond the workbook's own font collection, in index order.</summary>
    internal IReadOnlyList<OfficeXmlNode> AddedFonts => _addedFonts;

    /// <summary>Returns the runs of a cell whose text has run formatting, or null for plain text.</summary>
    internal XlsbTextRun[]? CreateRuns(ExcelSavedCell cell, uint styleIndex, string text) {
        var items = TextRuns.ReadRuns(cell);
        if (!XlsbCellTextRuns.HasFormattedRuns(items)) return null;
        return CreateRuns(items, GetCellFont(styleIndex), text, "rich cell text");
    }

    /// <summary>
    /// Returns the runs for <paramref name="items"/> whose concatenated text is <paramref name="text"/>, or null when
    /// none of the text has explicit run formatting. Runs without properties use <paramref name="cellFont"/>.
    /// </summary>
    internal XlsbTextRun[]? CreateRuns(OfficeXmlNode.ChildList items, ushort cellFont, string text, string purpose) {
        var result = new List<XlsbTextRun>(items.Count);
        int position = 0;
        bool hasExplicitFormatting = false;
        foreach (OfficeXmlNode run in items) {
            int length = Utilities.ExcelSanitizer.DecodeXString(run.Child(Spreadsheet, "t").InnerText).Length;
            if (length == 0) continue;
            OfficeXmlNode properties = run.Child(Spreadsheet, "rPr");
            bool isFormatted = properties.FirstChild.Exists;
            hasExplicitFormatting |= isFormatted;
            ushort font = isFormatted ? GetOrAddFont(properties, cellFont) : cellFont;
            if (result.Count == 0 || result[result.Count - 1].Font != font) result.Add(new XlsbTextRun(checked((ushort)position), font));
            position += length;
        }
        if (position != text.Length) {
            throw new NotSupportedException($"Native XLSB generation found {purpose} whose runs do not match its text.");
        }
        return hasExplicitFormatting ? result.ToArray() : null;
    }

    private ushort GetCellFont(uint styleIndex) {
        uint font = styleIndex < _cellFormats.Count ? _cellFormats[(int)styleIndex].UInt32Attribute("fontId") ?? 0U : 0U;
        return checked((ushort)font);
    }

    private ushort GetOrAddFont(OfficeXmlNode properties, ushort cellFont) {
        OfficeXmlNode font = CreateFont(properties, cellFont < _baseFonts.Count ? _baseFonts[cellFont] : default);
        string key = FontKey(font);
        if (_fontIndexes.TryGetValue(key, out ushort existing)) return existing;
        int index = _baseFonts.Count + _addedFonts.Count;
        if (index > ushort.MaxValue) throw new NotSupportedException("Native XLSB generation found more rich-text fonts than the BrtFont index can address.");
        // Refuse a font without a record here, where the text that uses it can still be left out.
        XlsbStylesheetPartWriter.CreateFontRecord(font);
        _addedFonts.Add(font);
        _fontIndexes.Add(key, (ushort)index);
        return (ushort)index;
    }

    // CT_RPrElt carries the CT_Font properties under run names; emit them in CT_Font's sequence. A run that omits
    // the typeface or size keeps the cell font's, as a missing ExcelRichTextRun font or size inherits it.
    private static OfficeXmlNode CreateFont(OfficeXmlNode properties, OfficeXmlNode cellFont) {
        // A repeated run can resolve to an existing font. Keep its candidate out of the retained stylesheet tree.
        OfficeXmlNode font = OfficeXmlNode.None.CreateElement(Spreadsheet, "font");
        foreach (string name in RunFontProperties) CopyProperty(font, properties.Child(Spreadsheet, name));
        OfficeXmlNode size = properties.Child(Spreadsheet, "sz");
        CopyProperty(font, size.Exists ? size : ExcelStylesheet.StyleCollection(cellFont, "sz"));
        CopyProperty(font, properties.Child(Spreadsheet, "color"));
        // A run without its own typeface inherits the cell's family, character set and scheme as well, unless it sets
        // them itself. The character set may be stored as an untyped element, so it is read by name.
        string? typeface = properties.Child(Spreadsheet, "rFont").Attribute("val");
        bool ownTypeface = typeface != null;
        if (ownTypeface) font.Append(font.CreateElement(Spreadsheet, "name")).SetAttribute("val", typeface);
        else CopyProperty(font, ExcelStylesheet.StyleCollection(cellFont, "name"));
        if (properties.Child(Spreadsheet, "family").Attribute("val") is string family) {
            font.Append(font.CreateElement(Spreadsheet, "family")).SetInt32Attribute("val", System.Xml.XmlConvert.ToInt32(family));
        } else if (!ownTypeface) {
            CopyProperty(font, ExcelStylesheet.StyleCollection(cellFont, "family"));
        }

        uint? charset = properties.Child(Spreadsheet, "charset").UInt32Attribute("val");
        if (charset.HasValue && charset.Value <= byte.MaxValue) {
            font.Append(font.CreateElement(Spreadsheet, "charset")).SetUInt32Attribute("val", charset.Value);
        } else if (!ownTypeface) {
            CopyProperty(font, ExcelStylesheet.StyleCollection(cellFont, "charset"));
        }
        OfficeXmlNode scheme = properties.Child(Spreadsheet, "scheme");
        if (scheme.Exists || !ownTypeface) CopyProperty(font, scheme.Exists ? scheme : ExcelStylesheet.StyleCollection(cellFont, "scheme"));
        return font;
    }

    private static void CopyProperty(OfficeXmlNode font, OfficeXmlNode property) {
        if (property.Exists) font.Append(property);
    }

    // Existing BrtFont records can have heights outside the range allowed when authoring a new font.
    private static string FontKey(OfficeXmlNode font) =>
        Convert.ToBase64String(XlsbStylesheetPartWriter.CreateFontRecord(font, forComparison: true).Payload);
}
