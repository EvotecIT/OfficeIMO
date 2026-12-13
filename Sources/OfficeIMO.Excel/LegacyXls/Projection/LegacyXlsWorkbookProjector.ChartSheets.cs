using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static partial class LegacyXlsWorkbookProjector {
        private const int ChartSheetSpreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int ChartSheetDrawing = OfficeXmlNamespaces.SpreadsheetDrawing;
        private const uint ChartSheetHorizontalAxisId = 48650112U;
        private const uint ChartSheetVerticalAxisId = 48672768U;

        private static void ProjectChartSheet(XlsChartSheet chartSheet, ExcelDocument document) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            OfficeXmlNode root = workbook.Root;
            if (root.IsNone) throw new InvalidOperationException("Workbook part is missing a workbook root.");
            OfficeXmlNode sheets = root.Child(ChartSheetSpreadsheet, "sheets");
            if (sheets.IsNone) sheets = root.AppendNew(ChartSheetSpreadsheet, "sheets");

            ExcelPartRef sheetPart = workbook.AddNewPart(ExcelPartKind.Chartsheet);
            ExcelPartRef drawingPart = sheetPart.AddNewPart(ExcelPartKind.Drawings);
            ExcelPartRef chartPart = drawingPart.AddNewPart(ExcelPartKind.Chart);
            chartPart.Feed(CreateChartSheetChart(chartSheet).OuterXml());
            drawingPart.Feed(CreateChartSheetDrawing(chartSheet.Name, drawingPart.GetIdOfPart(chartPart)).OuterXml());
            sheetPart.Feed(CreateChartSheet(sheetPart.GetIdOfPart(drawingPart)).OuterXml());

            uint greatestId = 0U;
            foreach (OfficeXmlNode existing in sheets.Children(ChartSheetSpreadsheet, "sheet")) {
                greatestId = Math.Max(greatestId, existing.UIntAttr("sheetId") ?? 0U);
            }
            OfficeXmlNode sheet = sheets.AppendNew(ChartSheetSpreadsheet, "sheet");
            sheet.SetAttribute(NsR, "id", workbook.GetIdOfPart(sheetPart));
            sheet.SetUInt32Attribute("sheetId", greatestId + 1U);
            sheet.SetAttribute("name", chartSheet.Name);
            switch (chartSheet.VisibilityKind) {
                case XlsSheetVisibility.Hidden:
                    sheet.SetAttribute("state", "hidden");
                    break;
                case XlsSheetVisibility.VeryHidden:
                    sheet.SetAttribute("state", "veryHidden");
                    break;
            }
            workbook.SaveRoot();
        }

        private static OfficeXmlNode CreateChartSheet(string? drawingRelationshipId) {
            OfficeXmlNode sheet = NewChartSheetRoot(ChartSheetSpreadsheet, "chartsheet");
            sheet.AppendNew(ChartSheetSpreadsheet, "sheetViews")
                .AppendNew(ChartSheetSpreadsheet, "sheetView").SetAttribute("workbookViewId", "0");
            AppendChartSheetMargins(sheet, ChartSheetSpreadsheet, "pageMargins");
            sheet.AppendNew(ChartSheetSpreadsheet, "drawing").SetAttribute(NsR, "id", drawingRelationshipId);
            return sheet;
        }

        private static OfficeXmlNode CreateChartSheetDrawing(string name, string? chartRelationshipId) {
            OfficeXmlNode drawing = NewChartSheetRoot(ChartSheetDrawing, "wsDr");
            OfficeXmlNode anchor = drawing.AppendNew(ChartSheetDrawing, "absoluteAnchor");
            SetChartSheetPosition(anchor.AppendNew(ChartSheetDrawing, "pos"));
            SetChartSheetExtent(anchor.AppendNew(ChartSheetDrawing, "ext"));
            OfficeXmlNode frame = anchor.AppendNew(ChartSheetDrawing, "graphicFrame");
            OfficeXmlNode nonVisual = frame.AppendNew(ChartSheetDrawing, "nvGraphicFramePr");
            OfficeXmlNode properties = nonVisual.AppendNew(ChartSheetDrawing, "cNvPr");
            properties.SetAttribute("id", "2");
            properties.SetAttribute("name", name);
            nonVisual.AppendNew(ChartSheetDrawing, "cNvGraphicFramePr");
            OfficeXmlNode transform = frame.AppendNew(ChartSheetDrawing, "xfrm");
            SetChartSheetPosition(transform.AppendNew(NsA, "off"));
            SetChartSheetExtent(transform.AppendNew(NsA, "ext"));
            OfficeXmlNode graphicData = frame.AppendNew(NsA, "graphic").AppendNew(NsA, "graphicData");
            graphicData.SetAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/chart");
            graphicData.AppendNew(NsC, "chart").SetAttribute(NsR, "id", chartRelationshipId);
            anchor.AppendNew(ChartSheetDrawing, "clientData");
            return drawing;
        }

        private static void SetChartSheetPosition(OfficeXmlNode position) {
            position.SetAttribute("x", "0");
            position.SetAttribute("y", "0");
        }

        private static void SetChartSheetExtent(OfficeXmlNode extent) {
            extent.SetAttribute("cx", "9144000");
            extent.SetAttribute("cy", "6858000");
        }

        private static OfficeXmlNode CreateChartSheetChart(XlsChartSheet chartSheet) {
            OfficeXmlNode space = NewChartSheetRoot(NsC, "chartSpace");
            space.AppendVal(NsC, "lang", "en-US");
            space.AppendVal(NsC, "roundedCorners", "0");
            OfficeXmlNode chart = space.AppendNew(NsC, "chart");
            AppendChartSheetTitle(chart, chartSheet.Name);
            chart.AppendVal(NsC, "autoTitleDeleted", "0");
            AppendChartSheetPlot(chart, chartSheet.ChartRecordsByChartType.Keys.FirstOrDefault());
            chart.AppendVal(NsC, "plotVisOnly", "1");
            chart.AppendVal(NsC, "dispBlanksAs", "gap");
            OfficeXmlNode print = space.AppendNew(NsC, "printSettings");
            print.AppendNew(NsC, "headerFooter");
            AppendChartSheetMargins(print, NsC, "pageMargins");
            print.AppendNew(NsC, "pageSetup");
            return space;
        }

        private static void AppendChartSheetTitle(OfficeXmlNode chart, string name) {
            OfficeXmlNode title = chart.AppendNew(NsC, "title");
            OfficeXmlNode rich = title.AppendNew(NsC, "tx").AppendNew(NsC, "rich");
            rich.AppendNew(NsA, "bodyPr");
            rich.AppendNew(NsA, "lstStyle");
            OfficeXmlNode run = rich.AppendNew(NsA, "p").AppendNew(NsA, "r");
            run.AppendNew(NsA, "rPr").SetAttribute("lang", "en-US");
            run.AppendNew(NsA, "t").SetInnerText(name);
            title.AppendNew(NsC, "layout");
            title.AppendVal(NsC, "overlay", "0");
        }

        private static void AppendChartSheetPlot(OfficeXmlNode chart, string? kind) {
            OfficeXmlNode plot = chart.AppendNew(NsC, "plotArea");
            plot.AppendNew(NsC, "layout");
            OfficeXmlNode layer;
            switch (kind) {
                case "Pie":
                case "BarOfPieOrPieOfPie":
                    layer = plot.AppendNew(NsC, "pieChart");
                    layer.AppendVal(NsC, "varyColors", "1");
                    layer.AppendVal(NsC, "firstSliceAng", "0");
                    return;
                case "Line":
                case "Area":
                    layer = plot.AppendNew(NsC, kind == "Line" ? "lineChart" : "areaChart");
                    layer.AppendVal(NsC, "grouping", "standard");
                    break;
                case "Scatter":
                    layer = plot.AppendNew(NsC, "scatterChart");
                    layer.AppendVal(NsC, "scatterStyle", "lineMarker");
                    break;
                default:
                    layer = plot.AppendNew(NsC, "barChart");
                    layer.AppendVal(NsC, "barDir", "col");
                    layer.AppendVal(NsC, "grouping", "clustered");
                    break;
            }
            layer.AppendVal(NsC, "varyColors", "0");
            layer.AppendVal(NsC, "axId", Text(ChartSheetHorizontalAxisId));
            layer.AppendVal(NsC, "axId", Text(ChartSheetVerticalAxisId));
            AppendChartSheetAxis(plot, ChartSheetHorizontalAxisId, ChartSheetVerticalAxisId, "b", category: kind != "Scatter");
            AppendChartSheetAxis(plot, ChartSheetVerticalAxisId, ChartSheetHorizontalAxisId, "l", category: false);
        }

        private static void AppendChartSheetAxis(OfficeXmlNode plot, uint id, uint crossId, string position, bool category) {
            OfficeXmlNode axis = plot.AppendNew(NsC, category ? "catAx" : "valAx");
            axis.AppendVal(NsC, "axId", Text(id));
            axis.AppendNew(NsC, "scaling").AppendVal(NsC, "orientation", "minMax");
            axis.AppendVal(NsC, "delete", "0");
            axis.AppendVal(NsC, "axPos", position);
            if (!category) {
                axis.AppendNew(NsC, "majorGridlines");
                OfficeXmlNode format = axis.AppendNew(NsC, "numFmt");
                format.SetAttribute("formatCode", "General");
                format.SetAttribute("sourceLinked", "1");
            }
            axis.AppendVal(NsC, "tickLblPos", "nextTo");
            axis.AppendVal(NsC, "crossAx", Text(crossId));
            axis.AppendVal(NsC, "crosses", "autoZero");
            if (category) {
                axis.AppendVal(NsC, "auto", "1");
                axis.AppendVal(NsC, "lblAlgn", "ctr");
                axis.AppendVal(NsC, "lblOffset", "100");
            } else {
                axis.AppendVal(NsC, "crossBetween", "between");
            }
        }

        private static void AppendChartSheetMargins(OfficeXmlNode parent, int namespaceId, string name) {
            OfficeXmlNode margins = parent.AppendNew(namespaceId, name);
            margins.SetAttribute(namespaceId == NsC ? "l" : "left", "0.7");
            margins.SetAttribute(namespaceId == NsC ? "r" : "right", "0.7");
            margins.SetAttribute(namespaceId == NsC ? "t" : "top", "0.75");
            margins.SetAttribute(namespaceId == NsC ? "b" : "bottom", "0.75");
            margins.SetAttribute("header", "0.3");
            margins.SetAttribute("footer", "0.3");
        }

        private static OfficeXmlNode NewChartSheetRoot(int namespaceId, string name) {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), namespaceId, name);
            return new OfficeXmlNode(tree, tree.Root);
        }
    }
}
