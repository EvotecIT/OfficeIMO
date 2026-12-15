using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static class SpreadsheetXmlReader {
    private const int Ns = OfficeXmlNamespaces.SpreadsheetML;

    internal static OfficeConversionResult<ExcelDocument, ExcelSpreadsheetXmlReport> Read(Stream input, ExcelSpreadsheetXmlOptions options) {
        XElement root = Utilities.ExcelXmlInput.Read(input, options.MaxInputBytes, options.MaxXmlDepth, options.MaxXmlElements,
            options.CancellationToken, Ss + "Cell", options.MaxCells);
        if (root.Name != Ss + "Workbook") throw new InvalidDataException("Input is not an XML Spreadsheet 2003 Workbook.");
        var context = new SpreadsheetXmlContext(options);
        context.Inspect(root, new[] { "Styles", "Worksheet", "Names", (X + "ExcelWorkbook").ToString() }, Array.Empty<string>());
        if (root.Element(X + "ExcelWorkbook") is XElement excelWorkbook)
            context.Inspect(excelWorkbook, new[] { (X + "Date1904").ToString() }, Array.Empty<string>());
        bool date1904 = root.Element(X + "ExcelWorkbook")?.Element(X + "Date1904") != null;
        XElement[] sheets = root.Elements(Ss + "Worksheet").ToArray();
        if (sheets.Length == 0 || sheets.Length > options.MaxWorksheets) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxWorksheets", options.MaxWorksheets, message: "XML Spreadsheet requires worksheets within MaxWorksheets.");
        var document = ExcelDocument.Create();
        try {
            OfficeXmlNode workbook = ExcelPartRef.Workbook(document).Root;
            OfficeXmlNode properties = workbook.Child(Ns, "workbookPr");
            if (properties.IsNone) {
                properties = workbook.CreateElement(Ns, "workbookPr");
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
            }
            properties.SetBooleanAttribute("date1904", date1904);
            document.EditWorkbookStyles(ownedStyles => {
                OfficeXmlNode stylesheet = ownedStyles.Root;
                var styles = SpreadsheetXmlStyles.Read(root.Element(Ss + "Styles"), stylesheet, context);
                var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (XElement source in sheets) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    string name = (string?)source.Attribute(Ss + "Name") ?? throw new InvalidDataException("Worksheet has no name.");
                    if (!names.Add(name) || name.Length == 0 || name.Length > 31 || name.IndexOfAny(new[] { '[', ']', ':', '*', '?', '/', '\\' }) >= 0)
                        throw new InvalidDataException("Invalid or duplicate worksheet name.");
                    var sheet = document.AddSheet(name);
                    context.Inspect(source, new[] { "Table", "Names", (X + "WorksheetOptions").ToString() }, new[] { "Name", "Protected", "RightToLeft" });

                    XElement? visible = source.Element(X + "WorksheetOptions")?.Element(X + "Visible");
                    if (visible?.Value is "SheetHidden" or "SheetVeryHidden") sheet.ApplyImportedVisibility(visible.Value == "SheetHidden", visible.Value == "SheetVeryHidden");
                    XElement[] tables = source.Elements(Ss + "Table").ToArray();
                    if (tables.Length > 1) throw new InvalidDataException("A worksheet cannot contain multiple tables.");
                    if (tables.Length == 1) ReadTable(tables[0], sheet, stylesheet, styles, context, date1904);
                    SpreadsheetXmlOptionsCodec.Read(source, sheet, context);
                }
                return true;
            });
            SpreadsheetXmlMetadata.ReadNames(root.Element(Ss + "Names"), workbook, null, context);
            for (int index = 0; index < sheets.Length; index++) SpreadsheetXmlMetadata.ReadNames(sheets[index].Element(Ss + "Names"), workbook, (uint)index, context);
            document.SpreadsheetXmlDigitWidth = context.ResolvedDigitWidth;
            return new(document, context.Report());
        } catch { document.Dispose(); throw; }
    }

    private static void ReadTable(XElement table, ExcelSheet sheet, OfficeXmlNode stylesheet, IReadOnlyDictionary<string, uint> styles,
        SpreadsheetXmlContext context, bool date1904) {
        context.Inspect(table, new[] { "Row", "Column" }, new[] { "ExpandedRowCount", "ExpandedColumnCount", "StyleID", "DefaultColumnWidth", "DefaultRowHeight" });
        uint tableStyle = Style(table, styles, styles.TryGetValue("Default", out uint defaultStyle) ? defaultStyle : 0);
        uint?[] columnStyles = SpreadsheetXmlGeometry.ReadColumns(table, sheet, stylesheet, styles, context);
        int[] occupied = new int[257];
        var merges = new List<string>();
        var annotations = new List<(XElement source, int row, int column)>();
        int rowIndex = 0;
        ExcelWorksheetGrid data = sheet.GetOrCreateSheetData();
        foreach (XElement sourceRow in table.Elements(Ss + "Row")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            int nextRow = Index(sourceRow, "Index", rowIndex + 1, 65536);
            Coordinate(nextRow, 1);
            if (nextRow <= rowIndex) throw new InvalidDataException("Worksheet row indexes must increase.");
            rowIndex = nextRow;
            context.Inspect(sourceRow, new[] { "Cell" }, new[] { "Index", "StyleID", "Hidden", "Height", "AutoFitHeight" });
            var row = new ExcelGridRow { RowIndex = (uint)rowIndex };
            if ((string?)sourceRow.Attribute(Ss + "Hidden") == "1") row.Hidden = true;
            string? height = (string?)sourceRow.Attribute(Ss + "Height");
            if (height != null) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(height, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) || double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > 409)
                    throw new InvalidDataException("Invalid XML Spreadsheet row height.");
                row.Height = value; row.CustomHeight = true;
            }
            uint rowStyle = Style(sourceRow, styles, tableStyle);
            if (sourceRow.Attribute(Ss + "StyleID") != null) { row.StyleIndex = rowStyle; row.CustomFormat = true; }
            int columnIndex = 0;
            foreach (XElement sourceCell in sourceRow.Elements(Ss + "Cell")) {
                context.Cell();
                int nextColumn = Index(sourceCell, "Index", columnIndex + 1, 256);
                Coordinate(rowIndex, nextColumn);
                if (nextColumn <= columnIndex) throw new InvalidDataException("Worksheet cell indexes must increase.");
                columnIndex = nextColumn;
                context.Inspect(sourceCell, new[] { "Data", "Comment", "NamedCell" }, new[] { "Index", "StyleID", "Formula", "MergeAcross", "MergeDown", "HRef", (X + "HRefScreenTip").ToString() });
                var cell = new ExcelGridCell { Reference = ExcelA1.CellReference(rowIndex, columnIndex), StyleIndex = Style(sourceCell, styles, sourceRow.Attribute(Ss + "StyleID") != null ? rowStyle : columnStyles[columnIndex] ?? tableStyle) };
                XElement[] values = sourceCell.Elements(Ss + "Data").ToArray();
                if (values.Length > 1) throw new InvalidDataException("A cell cannot contain multiple values.");
                if (values.Length == 1) ReadValue(values[0], cell, date1904, stylesheet, context);
                string? formula = (string?)sourceCell.Attribute(Ss + "Formula");
                if (formula != null) {
                    if (formula.Length > 8192) throw new InvalidDataException("Invalid XML Spreadsheet formula length.");
                    if (!formula.StartsWith("=", StringComparison.Ordinal)) {
                        context.Omitted("non-R1C1 formula dialect (cached values retained)");
                    } else {
                        string converted = ExcelFormulaSyntaxTree.Parse(formula.Substring(1), ExcelReferenceStyle.R1C1, rowIndex, columnIndex).ConvertReferences(ExcelReferenceStyle.A1);
                        if (cell.ValueType == ExcelCellValueType.InlineString) {
                            cell.ValueText = cell.InlineString!.InnerText; cell.InlineString = default; cell.ValueType = ExcelCellValueType.String;
                        }
                        cell.CellFormula = new ExcelGridFormula(converted);
                    }
                }
                row.Append(cell);
                int across = Nonnegative(sourceCell, "MergeAcross", 255), down = Nonnegative(sourceCell, "MergeDown", 65535);
                Coordinate(rowIndex + down, columnIndex + across);
                for (int covered = columnIndex; covered <= columnIndex + across; covered++) {
                    if (occupied[covered] >= rowIndex) throw new InvalidDataException("Overlapping XML Spreadsheet cells or merges.");
                    occupied[covered] = rowIndex + down;
                }
                if (across > 0 || down > 0) merges.Add(cell.Reference! + ":" + ExcelA1.CellReference(rowIndex + down, columnIndex + across));
                annotations.Add((sourceCell, rowIndex, columnIndex));
                columnIndex += across;
            }
            data.Append(row);
        }
        OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
        if (merges.Count > 0) {
            OfficeXmlNode mergeCells = ExcelSheet.InsertWorksheetElement(worksheet, "mergeCells");
            foreach (string reference in merges) {
                OfficeXmlNode merge = mergeCells.CreateElement(Ns, "mergeCell");
                merge.SetAttribute("ref", reference);
                mergeCells.Append(merge);
            }
        }
        foreach (var annotation in annotations) {
            XElement? value = annotation.source.Element(Ss + "Data");
            if (value?.HasElements == true && (string?)value.Attribute(Ss + "Type") == "String") {
                if (annotation.source.Attribute(Ss + "Formula") == null) sheet.SetRichText(annotation.row, annotation.column, SpreadsheetXmlRichText.Read(value, context));
                else context.Omitted("rich text in a formula cache (plain cached text retained)");
            }
            SpreadsheetXmlMetadata.ReadCell(annotation.source, sheet, annotation.row, annotation.column, context);
        }
        using Stream destination = ExcelPartRef.Worksheet(sheet).OpenWrite();
        ExcelXmlPartWriter.WritePreservingLineEndings(destination, writer => ExcelPartRef.WriteMarkup(worksheet, writer));
    }

    private static int Nonnegative(XElement element, string name, int maximum) {
        string? text = (string?)element.Attribute(Ss + name);
        if (text == null) return 0;
        if (!int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value) || value > maximum)
            throw new InvalidDataException("Invalid XML Spreadsheet " + name + ".");
        return value;
    }

    private static uint Style(XElement element, IReadOnlyDictionary<string, uint> styles, uint fallback) {
        string? name = (string?)element.Attribute(Ss + "StyleID");
        if (name == null) return fallback;
        return styles.TryGetValue(name, out uint value) ? value : throw new InvalidDataException("Unknown XML Spreadsheet style: " + name);
    }

    private static void ReadValue(XElement source, ExcelGridCell cell, bool date1904, OfficeXmlNode stylesheet, SpreadsheetXmlContext context) {
        context.Inspect(source, ((string?)source.Attribute(Ss + "Type") == "String" ? new[] { "B", "I", "U", "S", "Sub", "Sup", "Font" }.Select(name => (SpreadsheetXmlRichText.Html + name).ToString()).ToArray() : Array.Empty<string>()), new[] { "Type" });
        string text = source.Value;
        if (text.Length > 32767) throw new InvalidDataException("XML Spreadsheet cell text exceeds Excel's cell limit.");
        switch ((string?)source.Attribute(Ss + "Type")) {
            case "String":
                cell.ValueType = ExcelCellValueType.InlineString;
                ExcelGridMarkup.AppendInlineText(cell.GetOrCreateInlineString(), text);
                break;
            case "Number":
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) || double.IsNaN(number) || double.IsInfinity(number)) throw new InvalidDataException("Invalid XML Spreadsheet number.");
                cell.ValueType = ExcelCellValueType.Number; cell.ValueText = InvariantNumberText.GetExact(number); break;
            case "Boolean":
                if (text != "0" && text != "1") throw new InvalidDataException("Invalid XML Spreadsheet Boolean.");
                cell.ValueType = ExcelCellValueType.Boolean; cell.ValueText = text; break;
            case "DateTime":
                DateTime date;
                try { date = XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.Unspecified); }
                catch (FormatException exception) { throw new InvalidDataException("Invalid XML Spreadsheet date.", exception); }
                double serial = ExcelDateSystemConverter.ToSerial(date, date1904 ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred);
                cell.ValueType = ExcelCellValueType.Number; cell.ValueText = InvariantNumberText.GetExact(serial);
                cell.StyleIndex = SpreadsheetXmlStyles.EnsureDateStyle(stylesheet, cell.StyleIndex ?? 0, context);
                break;
            case "Error":
                if (!new[] { "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A" }.Contains(text)) throw new InvalidDataException("Invalid XML Spreadsheet error.");
                cell.ValueType = ExcelCellValueType.Error; cell.ValueText = text; break;
            default: throw new InvalidDataException("Unsupported XML Spreadsheet cell type.");
        }
    }
}
