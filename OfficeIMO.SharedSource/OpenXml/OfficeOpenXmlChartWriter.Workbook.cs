using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using System.Globalization;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartWriter {
        internal static byte[] BuildCategoryWorkbook(OfficeChartData data) {
            int columnCount = data.Series.Count + 1;
            using var workbook = new EmbeddedChartWorkbook(columnCount, data.Categories.Count + 1);
            OfficeXmlNode header = workbook.AddRow(1);
            workbook.AddString(header, "A1", " ");
            for (int index = 0; index < data.Series.Count; index++) {
                workbook.AddString(header, ColumnLetter(index + 2) + "1", data.Series[index].Name);
            }

            for (int index = 0; index < data.Categories.Count; index++) {
                int rowNumber = index + 2;
                string suffix = Text(rowNumber);
                OfficeXmlNode row = workbook.AddRow(rowNumber);
                workbook.AddString(row, "A" + suffix, data.Categories[index] ?? string.Empty);
                for (int series = 0; series < data.Series.Count; series++) {
                    EmbeddedChartWorkbook.AddNumber(row, ColumnLetter(series + 2) + suffix,
                        data.Series[series].Values[index]);
                }
            }

            return workbook.Save();
        }

        internal static byte[] BuildScatterWorkbook(OfficeChartData data) => BuildPointWorkbook(data, bubble: false);

        internal static byte[] BuildBubbleChartWorkbook(OfficeChartData data) {
            ArgumentNullException.ThrowIfNull(data);
            return BuildPointWorkbook(data, bubble: true);
        }

        private static byte[] BuildPointWorkbook(OfficeChartData data, bool bubble) {
            int columnsPerSeries = bubble ? 3 : 2;
            int maxPoints = data.Series.Max(series => bubble ? series.Values.Count : series.XValues!.Count);
            using var workbook = new EmbeddedChartWorkbook(data.Series.Count * columnsPerSeries, maxPoints + 1);
            OfficeXmlNode header = workbook.AddRow(1);
            var rows = new OfficeXmlNode[maxPoints];
            for (int index = 0; index < rows.Length; index++) {
                rows[index] = workbook.AddRow(index + 2);
            }

            IReadOnlyList<double> sharedX = bubble && data.Series.Any(series => series.XValues == null)
                ? ParseScatterCategories(data.Categories)
                : Array.Empty<double>();
            for (int index = 0; index < data.Series.Count; index++) {
                OfficeSeries series = data.Series[index];
                IReadOnlyList<double> xValues = series.XValues ?? sharedX;
                int column = index * columnsPerSeries + 1;
                string xColumn = ColumnLetter(column);
                string yColumn = ColumnLetter(column + 1);
                string? sizeColumn = bubble ? ColumnLetter(column + 2) : null;
                workbook.AddString(header, xColumn + "1", series.Name + " X");
                workbook.AddString(header, yColumn + "1", series.Name);
                if (sizeColumn != null) workbook.AddString(header, sizeColumn + "1", series.Name + " Size");

                for (int point = 0; point < series.Values.Count; point++) {
                    OfficeXmlNode row = rows[point];
                    string suffix = Text(point + 2);
                    EmbeddedChartWorkbook.AddNumber(row, xColumn + suffix, xValues[point]);
                    EmbeddedChartWorkbook.AddNumber(row, yColumn + suffix, series.Values[point]);
                    if (sizeColumn != null) EmbeddedChartWorkbook.AddNumber(row, sizeColumn + suffix, series.BubbleSizes![point]);
                }
            }

            return workbook.Save();
        }

        internal static string ColumnLetter(int column) {
            int dividend = column;
            string columnName = string.Empty;
            while (dividend > 0) {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - 1) / 26;
            }
            return columnName;
        }

        /// <summary>Writes the single-sheet workbook embedded in a chart, including its shared string indexes.</summary>
        private sealed class EmbeddedChartWorkbook : IDisposable {
            private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            private const string WorkbookPart = "/xl/workbook.xml";
            private const string ContentTypePrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
            private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            private readonly OfficeOpcEditablePackage _package = OfficeOpcEditablePackage.Create();
            private readonly Dictionary<string, int> _stringIndexes = new(StringComparer.Ordinal);
            private readonly OfficeXmlNode _sharedStrings;
            private readonly OfficeXmlNode _sheetData;
            private readonly string _spans;

            internal EmbeddedChartWorkbook(int columns, int rows) {
                const string relationships = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
                _package.AddRelationship(null, relationships + "officeDocument", "xl/workbook.xml");
                string sheetId = _package.AddRelationship(WorkbookPart, relationships + "worksheet", "worksheets/sheet1.xml");
                _package.AddRelationship(WorkbookPart, relationships + "sharedStrings", "sharedStrings.xml");
                OfficeXmlNode workbook = CreatePart(WorkbookPart, "sheet.main", "workbook");
                OfficeXmlNode sheet = workbook.AppendNew(Spreadsheet, "sheets").AppendNew(Spreadsheet, "sheet");
                sheet.SetAttribute("name", "Sheet1");
                sheet.SetAttribute("sheetId", "1");
                sheet.SetAttribute(NsR, "id", sheetId);

                OfficeXmlNode worksheet = CreatePart("/xl/worksheets/sheet1.xml", "worksheet", "worksheet");
                worksheet.AppendNew(Spreadsheet, "dimension").SetAttribute("ref", "A1:" + ColumnLetter(columns) + Text(rows));
                _sheetData = worksheet.AppendNew(Spreadsheet, "sheetData");
                _sharedStrings = CreatePart("/xl/sharedStrings.xml", "sharedStrings", "sst");
                _spans = "1:" + Text(columns);
            }

            internal OfficeXmlNode AddRow(int number) {
                OfficeXmlNode row = _sheetData.AppendNew(Spreadsheet, "row");
                row.SetInt32Attribute("r", number);
                row.SetAttribute("spans", _spans);
                return row;
            }

            internal void AddString(OfficeXmlNode row, string address, string value) {
                if (!_stringIndexes.TryGetValue(value, out int index)) {
                    index = _stringIndexes.Count;
                    _stringIndexes.Add(value, index);
                    string text = value.Replace("\r\n", "\n").Replace('\r', '\n');
                    _sharedStrings.AppendNew(Spreadsheet, "si").AppendNew(Spreadsheet, "t").SetInnerText(text);
                }
                OfficeXmlNode cell = row.AppendNew(Spreadsheet, "c");
                cell.SetAttribute("r", address);
                cell.SetAttribute("t", "s");
                cell.AppendNew(Spreadsheet, "v").SetInnerText(Text(index));
            }

            internal static void AddNumber(OfficeXmlNode row, string address, double value) {
                OfficeXmlNode cell = row.AppendNew(Spreadsheet, "c");
                cell.SetAttribute("r", address);
                cell.AppendNew(Spreadsheet, "v").SetInnerText(OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture));
            }

            internal byte[] Save() {
                using var output = new MemoryStream();
                _package.Save(output);
                return output.ToArray();
            }

            private OfficeXmlNode CreatePart(string path, string contentType, string rootName) {
                OfficeXmlTree tree = _package.CreateXmlPart(path, ContentTypePrefix + contentType + "+xml", Spreadsheet, rootName);
                tree.DeclareNamespace(tree.Root, "x", SpreadsheetNamespace);
                return new OfficeXmlNode(tree, tree.Root);
            }

            public void Dispose() => _package.Dispose();
        }
    }
}
