using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartWriter {
        private const string WorkbookNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string WorkbookPartName = "/xl/workbook.xml";
        private const string WorksheetPartName = "/xl/worksheets/sheet1.xml";
        private const string SharedStringsPartName = "/xl/sharedStrings.xml";
        private const string WorkbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        private const string SpreadsheetContentTypePrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        private static readonly XmlWriterSettings WorkbookXmlSettings = new() { Encoding = new System.Text.UTF8Encoding(false) };

        internal static byte[] BuildCategoryWorkbook(OfficeChartData data) => WriteWorkbook(data, columnsPerSeries: 1);

        internal static byte[] BuildScatterWorkbook(OfficeChartData data) => WriteWorkbook(data, columnsPerSeries: 2);

        internal static byte[] BuildBubbleChartWorkbook(OfficeChartData data) => WriteWorkbook(data, columnsPerSeries: 3);

        private static byte[] WriteWorkbook(OfficeChartData data, int columnsPerSeries) {
            bool numeric = columnsPerSeries > 1;
            int totalColumns = data.Series.Count * columnsPerSeries + (numeric ? 0 : 1);
            int pointCount = numeric ? data.Series.Max(series => series.Values.Count) : data.Categories.Count;
            IReadOnlyList<double>? sharedX = numeric && data.Series.Any(series => series.XValues == null)
                ? ParseScatterCategories(data.Categories) : null;
            string[] columns = Enumerable.Range(1, totalColumns).Select(ColumnLetter).ToArray();
            var sharedStrings = new List<string>();
            var stringIndexes = new Dictionary<string, int>(StringComparer.Ordinal);
            int IndexOf(string value) {
                if (!stringIndexes.TryGetValue(value, out int index)) {
                    index = sharedStrings.Count;
                    stringIndexes.Add(value, index);
                    sharedStrings.Add(value);
                }
                return index;
            }

            int[] headers = new int[totalColumns];
            int column = 0;
            if (!numeric) headers[column++] = IndexOf(" ");
            foreach (OfficeSeries series in data.Series) {
                if (numeric) headers[column++] = IndexOf(series.Name + " X");
                headers[column++] = IndexOf(series.Name);
                if (columnsPerSeries == 3) headers[column++] = IndexOf(series.Name + " Size");
            }
            int[] categories = numeric ? Array.Empty<int>() : data.Categories.Select(value => IndexOf(value ?? string.Empty)).ToArray();

            using var package = OfficeOpcEditablePackage.Create();
            OfficeXmlTree types = package.ContentTypes;
            int xmlDefault = types.FindNextSibling(types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default"),
                OfficeXmlNamespaces.ContentTypes, "Default");
            types.SetAttribute(xmlDefault, OfficeXmlNamespaces.None, "ContentType", WorkbookContentType);
            types.Remove(xmlDefault);
            types.InsertBefore(types.Root, xmlDefault, types.FirstChildOf(types.Root));

            string sheetId = NewWorkbookRelationshipId();
            package.CreateStreamedPart(WorkbookPartName, null, stream => WriteWorkbookXml(stream, "workbook", writer => {
                writer.WriteStartElement("x", "sheets", WorkbookNamespace);
                writer.WriteStartElement("x", "sheet", WorkbookNamespace);
                writer.WriteAttributeString("name", "Sheet1");
                writer.WriteAttributeString("sheetId", "1");
                writer.WriteAttributeString("r", "id", RelationshipNamespace, sheetId);
                writer.WriteEndElement();
                writer.WriteEndElement();
            }));
            package.CreateStreamedPart(WorksheetPartName, SpreadsheetContentTypePrefix + "worksheet+xml",
                stream => WriteWorkbookXml(stream, "worksheet", writer =>
                    WriteChartWorksheet(writer, data, columnsPerSeries, pointCount, sharedX, columns, headers, categories)));
            package.CreateStreamedPart(SharedStringsPartName, SpreadsheetContentTypePrefix + "sharedStrings+xml",
                stream => WriteWorkbookXml(stream, "sst", writer => {
                    foreach (string value in sharedStrings) {
                        writer.WriteStartElement("x", "si", WorkbookNamespace);
                        writer.WriteElementString("x", "t", WorkbookNamespace, value);
                        writer.WriteEndElement();
                    }
                }));
            package.AddRelationship(null, RelationshipNamespace + "/officeDocument", WorkbookPartName, id: NewWorkbookRelationshipId());
            package.AddRelationship(WorkbookPartName, RelationshipNamespace + "/worksheet", WorksheetPartName, id: sheetId);
            package.AddRelationship(WorkbookPartName, RelationshipNamespace + "/sharedStrings", SharedStringsPartName, id: NewWorkbookRelationshipId());

            using var output = new MemoryStream();
            package.Save(output);
            return output.ToArray();
        }

        private static void WriteChartWorksheet(XmlWriter writer, OfficeChartData data, int columnsPerSeries,
            int pointCount, IReadOnlyList<double>? sharedX, string[] columns, int[] headers, int[] categories) {
            bool numeric = columnsPerSeries > 1;
            string span = "1:" + columns.Length.ToString(CultureInfo.InvariantCulture);
            writer.WriteStartElement("x", "dimension", WorkbookNamespace);
            writer.WriteAttributeString("ref", "A1:" + columns[columns.Length - 1] + (pointCount + 1).ToString(CultureInfo.InvariantCulture));
            writer.WriteEndElement();
            writer.WriteStartElement("x", "sheetData", WorkbookNamespace);
            StartWorkbookRow(writer, "1", span);
            for (int header = 0; header < headers.Length; header++) {
                WriteWorkbookCell(writer, columns[header] + "1", headers[header].ToString(CultureInfo.InvariantCulture), sharedString: true);
            }
            writer.WriteEndElement();

            // Compact finished numeric series as rows advance. Short series do not cost work in the remaining rows.
            int[] active = Enumerable.Range(0, data.Series.Count).ToArray();
            int activeCount = active.Length;
            for (int point = 0; point < pointCount; point++) {
                string row = (point + 2).ToString(CultureInfo.InvariantCulture);
                StartWorkbookRow(writer, row, span);
                if (!numeric) WriteWorkbookCell(writer, "A" + row, categories[point].ToString(CultureInfo.InvariantCulture), sharedString: true);
                int remaining = 0;
                for (int index = 0; index < activeCount; index++) {
                    int seriesIndex = active[index];
                    OfficeSeries series = data.Series[seriesIndex];
                    if (point >= series.Values.Count) continue;
                    active[remaining++] = seriesIndex;
                    int column = numeric ? seriesIndex * columnsPerSeries : seriesIndex + 1;
                    if (numeric) {
                        double x = (series.XValues ?? sharedX!)[point];
                        WriteWorkbookNumber(writer, columns[column++] + row, x);
                    }
                    WriteWorkbookNumber(writer, columns[column++] + row, series.Values[point]);
                    if (columnsPerSeries == 3) WriteWorkbookNumber(writer, columns[column] + row, series.BubbleSizes![point]);
                }
                activeCount = remaining;
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }

        private static void StartWorkbookRow(XmlWriter writer, string row, string span) {
            writer.WriteStartElement("x", "row", WorkbookNamespace);
            writer.WriteAttributeString("r", row);
            writer.WriteAttributeString("spans", span);
        }

        private static void WriteWorkbookNumber(XmlWriter writer, string reference, double value) =>
            WriteWorkbookCell(writer, reference, OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture), sharedString: false);

        private static void WriteWorkbookCell(XmlWriter writer, string reference, string value, bool sharedString) {
            writer.WriteStartElement("x", "c", WorkbookNamespace);
            writer.WriteAttributeString("r", reference);
            if (sharedString) writer.WriteAttributeString("t", "s");
            writer.WriteElementString("x", "v", WorkbookNamespace, value);
            writer.WriteEndElement();
        }

        private static void WriteWorkbookXml(Stream stream, string root, Action<XmlWriter> body) {
            using XmlWriter writer = XmlWriter.Create(stream, WorkbookXmlSettings);
            writer.WriteStartDocument();
            writer.WriteStartElement("x", root, WorkbookNamespace);
            body(writer);
            writer.WriteEndElement();
        }

        private static string NewWorkbookRelationshipId() => "R" + Guid.NewGuid().ToString("N").Substring(0, 16);

        internal static string ColumnLetter(int column) {
            int dividend = column;
            string columnName = string.Empty;
            while (dividend > 0) {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            return columnName;
        }
    }
}
