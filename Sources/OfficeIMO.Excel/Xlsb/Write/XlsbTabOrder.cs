using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// The tabs of a new workbook. While content is encoded, sheets are numbered by worksheet, followed by the chart sheets;
    /// the file counts them by their place in the workbook.
    /// </summary>
    internal sealed class XlsbTabOrder {
        private readonly int _worksheets;
        private readonly Dictionary<int, int> _positions = new();
        private readonly List<string> _chartSheets = new();

        /// <param name="document">The workbook being written.</param>
        /// <param name="sheets">Its worksheets, in output order.</param>
        /// <param name="chartSheets">The workbook relationships of the chart sheets that are written, by the name of their part in the document.</param>
        internal XlsbTabOrder(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, IReadOnlyDictionary<string, string> chartSheets) {
            _worksheets = sheets.Count;
            var tabs = new List<Tab>();
            foreach ((string name, uint state, ExcelPartRef part) in Read(document)) {
                int index = part.Kind == ExcelPartKind.Worksheet ? SheetNameLookup.IndexOf(sheets, name, static sheet => sheet.Name) : -1;
                string? relationship = index >= 0 ? "rId" + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : chartSheets.TryGetValue(part.Name, out string? id) ? id : null;
                if (relationship == null) continue;
                if (index < 0) {
                    index = _worksheets + _chartSheets.Count;
                    _chartSheets.Add(name);
                }
                _positions[index] = tabs.Count;
                tabs.Add(new Tab(name, state, relationship));
            }
            Tabs = tabs;
        }

        internal IReadOnlyList<Tab> Tabs { get; }

        /// <summary>The place in the workbook of a sheet number.</summary>
        internal int Position(int sheet) => _positions[sheet];

        /// <summary>The number of the chart sheet called <paramref name="name"/>, or -1.</summary>
        internal int FindChartSheet(string name) => SheetNameLookup.IndexOf(_chartSheets, name) is >= 0 and int index ? _worksheets + index : -1;

        internal static IEnumerable<(string Name, uint State, ExcelPartRef Part)> Read(ExcelDocument document) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            foreach (OfficeXmlNode sheet in XlsbWorkbookMarkup.Child(workbook.Root, "sheets").Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) {
                uint state = sheet.Attribute("state") switch { "hidden" => 1U, "veryHidden" => 2U, _ => 0U };
                yield return (sheet.Attribute("name") ?? string.Empty, state, workbook.GetPartById(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id")));
            }
        }

        internal sealed record Tab(string Name, uint State, string RelationshipId);
    }
}
