using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Excel's default chart sheet extent: the chart fills the sheet, and Excel fits it to the window (zoomToFit).
        private const long ChartSheetWidthEmus = 8674100L;
        private const long ChartSheetHeightEmus = 6300107L;

        /// <summary>
        /// Gets the workbook's chart sheets, in workbook order, including chart sheets loaded with the workbook.
        /// </summary>
        public IReadOnlyList<ExcelChartSheet> ChartSheets {
            get {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                var chartSheets = new List<ExcelChartSheet>();
                foreach (OfficeXmlNode sheet in workbook.Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet")) {
                    if (sheet.UInt32Attribute("sheetId") is not uint sheetId) continue;
                    if (workbook.GetPartById(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id")).Kind != ExcelPartKind.Chartsheet) continue;
                    chartSheets.Add(new ExcelChartSheet(this, sheetId));
                }
                return chartSheets;
            }
        }

        /// <summary>The names of all sheets, worksheets and chart sheets alike, in the order of their tabs.</summary>
        internal IReadOnlyList<string> GetTabNames() => ReadSheetElements().Select(static sheet => sheet.Attribute("name") ?? string.Empty).ToArray();

        /// <summary>
        /// Moves a newly built worksheet chart onto a new chart sheet appended to the workbook: the chart part is related
        /// from the chart sheet's drawing and its worksheet anchor is removed.
        /// </summary>
        internal ExcelChart MoveChartToNewChartSheet(ExcelChart chart, string? requestedName) {
            ExcelSheet worksheet = chart.HostWorksheet ?? throw new InvalidOperationException("The chart is already on a chart sheet.");
            ExcelChartSheet chartSheet = Locking.ExecuteWrite(EnsureLock(), () => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                string name = string.IsNullOrWhiteSpace(requestedName)
                    ? NextChartSheetName()
                    : ValidateOrSanitizeSheetName(requestedName!, ExcelSheetNameValidationMode.Sanitize, currentSheetName: null);
                ExcelPartRef chartPart = chart.ChartPart;
                (OfficeXmlNode frame, ExcelPartRef sourceDrawing) = chart.DrawingLocation;
                OfficeXmlNode sourceProperties = frame.Child(Xdr, "nvGraphicFramePr").Child(Xdr, "cNvPr");

                ExcelPartRef chartSheetPart = workbook.AddNewPart(ExcelPartKind.Chartsheet);
                ExcelPartRef drawing = chartSheetPart.AddNewPart(ExcelPartKind.Drawings);
                drawing.AddRelatedPart(chartPart);
                string chartId = drawing.GetIdOfPart(chartPart)!;
                OfficeXmlNode drawingRoot = drawing.SetRootMarkup(Encoding.UTF8.GetBytes(ChartSheetDrawingMarkup(chartId)));
                OfficeXmlNode properties = drawingRoot.Descendants(Xdr, "cNvPr").First();
                foreach (string attribute in new[] { "name", "descr", "title" }) {
                    string? value = sourceProperties.Attribute(attribute);
                    if (value != null) properties.SetAttribute(attribute, value);
                }
                drawing.SaveRoot();
                chartSheetPart.SetRootMarkup(Encoding.UTF8.GetBytes(ChartSheetMarkup(chartSheetPart.GetIdOfPart(drawing)!)));
                chartSheetPart.SaveRoot();

                RemoveWorksheetChartAnchor(worksheet, frame, sourceDrawing, chartPart);

                OfficeXmlNode workbookRoot = workbook.Root;
                OfficeXmlNode sheets = workbookRoot.Child(spreadsheet, "sheets");
                if (sheets.IsNone) sheets = workbookRoot.Append(workbookRoot.CreateElement(spreadsheet, "sheets"));
                uint sheetId = ReadSheetElements().Select(sheet => ReadSheetId(sheet) ?? 0U).DefaultIfEmpty(0U).Max() + 1U;
                OfficeXmlNode entry = sheets.CreateElement(spreadsheet, "sheet");
                entry.SetAttribute("name", name);
                entry.SetUInt32Attribute("sheetId", sheetId);
                entry.SetAttribute(OfficeXmlNamespaces.Relationships, "id", workbook.GetIdOfPart(chartSheetPart)!);
                sheets.Append(entry);
                workbook.SaveRoot();

                DisqualifyDirectDataSetFastSaveState();
                MarkSheetCacheDirty();
                MarkRequiresSavePreflight();
                return new ExcelChartSheet(this, sheetId);
            });
            return new ExcelChart(chartSheet);
        }

        /// <summary>Puts a newly built worksheet chart in the place of the chart of a chart sheet.</summary>
        internal void MoveChartToExistingChartSheet(ExcelChart chart, ExcelChart target) {
            ExcelSheet worksheet = chart.HostWorksheet ?? throw new InvalidOperationException("The chart is already on a chart sheet.");
            (OfficeXmlNode frame, ExcelPartRef drawing) = chart.DrawingLocation;
            ExcelPartRef source = chart.ChartPart;
            target.ChartPart.Feed(source.Root.OuterXml());
            RemoveWorksheetChartAnchor(worksheet, frame, drawing, source);
        }

        /// <summary>Puts a chart into a frame of the same drawing, which has none yet, and removes the frame and anchor it was added with.</summary>
        internal static void MoveChartToFrame(ExcelChart chart, OfficeXmlNode target) {
            (OfficeXmlNode frame, ExcelPartRef drawing) = chart.DrawingLocation;
            OfficeXmlNode graphic = frame.Child(A, "graphic");
            graphic.Remove();
            target.Append(graphic);
            frame.Parent.Remove();
            drawing.SaveRoot();
        }

        // Removes a moved chart's anchor and relationship from its worksheet drawing, and the drawing once it is empty.
        private static void RemoveWorksheetChartAnchor(ExcelSheet worksheet, OfficeXmlNode frame, ExcelPartRef drawing, ExcelPartRef chartPart) {
            OfficeXmlNode anchor = frame.Parent;
            if (anchor.Exists && !anchor.Is(Xdr, "wsDr")) anchor.Remove(); else frame.Remove();
            drawing.DeletePart(chartPart);
            OfficeXmlNode root = drawing.Root;
            if (root.Exists && root.FirstChild.Exists) {
                drawing.SaveRoot();
                return;
            }
            OfficeXmlNode element = ExcelPartRef.WorksheetDrawingElement(worksheet);
            if (element.Exists) element.Remove();
            ExcelPartRef.Worksheet(worksheet).DeletePart(drawing);
            ExcelPartRef.SaveWorksheetElement(worksheet);
            worksheet.MarkRequiresSavePreparation();
        }

        // Excel's naming for new chart sheets: Chart1, Chart2, ...
        private string NextChartSheetName() {
            var existing = new HashSet<string>(ReadSheetElements().Select(sheet => sheet.Attribute("name") ?? string.Empty),
                StringComparer.OrdinalIgnoreCase);
            for (int index = 1; ; index++) {
                string candidate = "Chart" + index.ToString(CultureInfo.InvariantCulture);
                if (!existing.Contains(candidate)) return candidate;
            }
        }

        private static string ChartSheetMarkup(string drawingId) =>
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            "<sheetPr/><sheetViews><sheetView zoomScale=\"100\" workbookViewId=\"0\" zoomToFit=\"1\"/></sheetViews>" +
            "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>" +
            "<drawing r:id=\"" + drawingId + "\"/></chartsheet>";

        private static string ChartSheetDrawingMarkup(string chartId) =>
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" " +
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/>" +
            "<xdr:ext cx=\"" + ChartSheetWidthEmus.ToString(CultureInfo.InvariantCulture) + "\" cy=\"" +
            ChartSheetHeightEmus.ToString(CultureInfo.InvariantCulture) + "\"/>" +
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/>" +
            "<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>" +
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>" +
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
            "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"" + chartId + "\"/>" +
            "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>";

        /// <summary>Removes a chart sheet with its parts, keeping local names and workbook views on their sheets.</summary>
        internal void RemoveChartSheet(ExcelChartSheet chartSheet) {
            Locking.ExecuteWrite(EnsureLock(), () => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode entry = chartSheet.Entry;
                ExcelPartRef part = chartSheet.Part;
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                OfficeXmlNode workbookRoot = workbook.Root;
                List<OfficeXmlNode> entries = workbookRoot.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet").ToList();
                int position = entries.IndexOf(entry);
                if (!entries.Where((sheet, index) => index != position).Any(sheet => sheet.Attribute("state") is not ("hidden" or "veryHidden"))) {
                    throw new InvalidOperationException("A workbook needs at least one visible sheet.");
                }

                ExcelChartDataRange? dataRange = chartSheet.Chart?.DataRange;
                entry.Remove();
                workbook.DeletePart(part);

                // Local names of the removed sheet go with it; later sheets move up one position.
                foreach (OfficeXmlNode name in workbookRoot.Child(spreadsheet, "definedNames").Children(spreadsheet, "definedName").ToList()) {
                    if (name.UInt32Attribute("localSheetId") is not uint scope) continue;
                    if (scope == position) name.Remove();
                    else if (scope > position) name.SetUInt32Attribute("localSheetId", scope - 1U);
                }
                OfficeXmlNode definedNames = workbookRoot.Child(spreadsheet, "definedNames");
                if (definedNames.Exists && !definedNames.FirstChild.Exists) definedNames.Remove();
                uint last = (uint)(entries.Count - 2);
                foreach (OfficeXmlNode view in workbookRoot.Child(spreadsheet, "bookViews").Children(spreadsheet, "workbookView").ToList()) {
                    foreach (string attribute in new[] { "activeTab", "firstSheet" }) {
                        if (view.UInt32Attribute(attribute) is uint tab && tab > 0 && tab >= position) {
                            view.SetUInt32Attribute(attribute, Math.Min(tab - 1U, last));
                        }
                    }
                }
                workbook.SaveRoot();
                if (dataRange != null) ReleaseOwnedChartDataRange(dataRange);

                DisqualifyDirectDataSetFastSaveState();
                MarkSheetCacheDirty();
                MarkRequiresSavePreflight();
            });
        }
    }
}
