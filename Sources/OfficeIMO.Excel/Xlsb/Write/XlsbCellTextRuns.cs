using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Reads the formatting runs and stored text for one native save.</summary>
internal sealed class XlsbCellTextRuns {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private readonly OfficeXmlNode _sharedStringTable;
    private readonly XlsbStylesheet? _sourceStylesheet;
    private List<OfficeXmlNode>? _sharedStrings;
    private SharedStringCache? _sharedStringValues;

    /// <param name="sharedStrings">The workbook shared-string table.</param>
    /// <param name="sourceStylesheet">The loaded XLSB stylesheet that native source runs refer to, when rewriting.</param>
    internal XlsbCellTextRuns(OfficeXmlNode sharedStrings, XlsbStylesheet? sourceStylesheet = null) {
        _sharedStringTable = sharedStrings;
        _sourceStylesheet = sourceStylesheet;
    }

    internal static XlsbCellTextRuns ForWorkbook(ExcelDocument document, XlsbStylesheet? sourceStylesheet = null) =>
        new XlsbCellTextRuns(ExcelPartRef.Workbook(document).WorkbookSharedStrings.Root, sourceStylesheet);

    /// <summary>Reads the stored SpreadsheetML type; a value outside the schema's types throws a FormatException.</summary>
    internal static string? ReadCellType(ExcelSavedCell cell) {
        string? type = cell.TypeText;
        if (type is null or "n" or "b" or "d" or "e" or "s" or "str" or "inlineStr") return type;
        throw new FormatException($"Invalid SpreadsheetML cell type '{type}'.");
    }

    /// <summary>Reads a cell's text using the native writer's workbook snapshot.</summary>
    internal string ReadText(ExcelSheet sheet, ExcelSavedCell cell, string? type, string rawValue) {
        switch (type) {
            case "s":
                if (!ExcelSheet.TryParseCellTextSharedStringIndex(rawValue, out int index)) return string.Empty;
                return (_sharedStringValues ??= sheet.BuildCellTextSharedStringSnapshot()).Get(index) ?? string.Empty;
            case "inlineStr":
                if (cell.StoredInlineText is string stored) return Utilities.ExcelSanitizer.DecodeXString(stored);
                OfficeXmlNode inline = cell.InlineString;
                OfficeXmlNode text = inline.Child(Spreadsheet, "t");
                if (text.Exists) return Utilities.ExcelSanitizer.DecodeXString(text.InnerText);
                var decoded = new StringBuilder();
                foreach (OfficeXmlNode run in inline.Children(Spreadsheet, "r")) {
                    decoded.Append(Utilities.ExcelSanitizer.DecodeXString(run.Child(Spreadsheet, "t").InnerText));
                }
                return decoded.ToString();
            case "str":
                return Utilities.ExcelSanitizer.DecodeXString(rawValue);
            default:
                return rawValue;
        }
    }

    internal OfficeXmlNode.ChildList ReadRuns(ExcelSavedCell cell) {
        OfficeXmlNode inline = cell.InlineString;
        if (inline.Exists) return inline.Children(Spreadsheet, "r");
        if (ReadCellType(cell) != "s"
            || !ExcelSheet.TryParseCellTextSharedStringIndex(cell.ValueText, out int index)) return default;
        _sharedStrings ??= _sharedStringTable.Children(Spreadsheet, "si").ToList();
        return index >= 0 && index < _sharedStrings.Count ? _sharedStrings[index].Children(Spreadsheet, "r") : default;
    }

    /// <summary>Whether the cell text carries run formatting.</summary>
    internal bool HasFormattedRuns(ExcelSavedCell cell) => HasFormattedRuns(ReadRuns(cell));

    internal static bool HasFormattedRuns(OfficeXmlNode.ChildList runs) {
        foreach (OfficeXmlNode run in runs) {
            if (run.Child(Spreadsheet, "rPr").FirstChild.Exists) return true;
        }
        return false;
    }

    /// <summary>Whether the cell's runs are the ones projected from the native source cell, so its record can be kept.</summary>
    internal bool MatchesSource(ExcelSavedCell cell, XlsbCell source) {
        OfficeXmlNode projected = XlsbWorkbookProjector.CreateRichText(source, _sourceStylesheet);
        if (projected.IsNone) return !HasFormattedRuns(cell);
        var current = ReadRuns(cell).GetEnumerator();
        foreach (OfficeXmlNode expected in projected.Children(Spreadsheet, "r")) {
            if (!current.MoveNext()
                || !string.Equals(current.Current.ChildText(Spreadsheet, "t"), expected.ChildText(Spreadsheet, "t"), StringComparison.Ordinal)
                || !XlsbProjectionXmlComparer.SameContent(current.Current.Child(Spreadsheet, "rPr"), expected.Child(Spreadsheet, "rPr"))) {
                return false;
            }
        }
        return !current.MoveNext();
    }
}
