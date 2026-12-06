using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private (XElement Element, double Height) WritePositionedGroupedMatrix(ReportCrossTabItem matrix,
        ReportCrossTabHierarchyLayout hierarchy, double availableWidth, double bodyHeight, double headerHeight, PositionedBinding binding) {
        const string location = "Crystal grouped cross-tab";
        var definition = matrix.Definition;
        var layout = matrix.Layout;
        var firstMeasure = definition.Measures[0];
        var secondMeasure = definition.Measures[1];
        if (definition.Dataset != binding.Dataset.Name ||
            definition.RowAxes.Any(axis => axis.Grouping != ReportCrossTabGrouping.FieldValue) ||
            definition.ColumnAxes[0].Grouping != ReportCrossTabGrouping.CalendarYear ||
            definition.ColumnAxes[1] != new ReportCrossTabAxis(definition.ColumnAxes[0].Field, ReportCrossTabGrouping.CalendarQuarter) ||
            firstMeasure.Operation != ReportCrossTabOperation.Sum || secondMeasure.Operation != ReportCrossTabOperation.Average ||
            firstMeasure.Field != secondMeasure.Field || firstMeasure.Floating || secondMeasure.Floating ||
            binding.Dataset.FieldTypes?.TryGetValue(firstMeasure.Field, out Type? type) != true || type != typeof(decimal)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_FIELDS", location,
                "The grouped cross-tab requires two row fields, a calendar year and quarter on the same date, and a decimal sum and average.");
        }

        double measureLabelWidth = layout.LabelWidth - hierarchy.ParentRowWidth - hierarchy.DetailRowWidth;
        double totalWidth = layout.RowTotalWidth ?? layout.ColumnWidth;
        double width = layout.LabelWidth + totalWidth + 2 * layout.ColumnWidth;
        double height = layout.HeaderHeight + 3 * layout.RowHeight;
        if (matrix.Rectangle.Left + width > availableWidth + .001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_SIZE", location,
                "The grouped cross-tab template exceeds the printable report width.");
        }

        // A static leaf under each dynamic parent sums the parent's group at that
        // intersection. Only the remaining leaf introduces the narrower detail scope.
        var (rowParent, rowParentGroup, rowParentSort) = CrossTabAxis(binding, definition.RowAxes[0].Field);
        var (rowDetail, rowDetailGroup, rowDetailSort) = CrossTabAxis(binding, definition.RowAxes[1].Field);
        var rowMembers = new[] {
            Member(Header(layout.RowLabel, hierarchy.ParentRowWidth + hierarchy.DetailRowWidth, layout.TotalLabel)),
            Member(rowParentGroup, rowParentSort, Header(layout.RowLabel, hierarchy.ParentRowWidth, "=" + rowParent, expression: true),
                new XElement(_ns + "TablixMembers",
                    Member(Header(layout.RowLabel, hierarchy.DetailRowWidth, layout.TotalLabel)),
                    Member(rowDetailGroup, rowDetailSort, Header(layout.RowLabel, hierarchy.DetailRowWidth, "=" + rowDetail, expression: true))))
        };
        var (year, yearGroup, yearSort) = CrossTabAxis(binding, definition.ColumnAxes[0].Field, ReportCrossTabGrouping.CalendarYear);
        var (quarter, quarterGroup, quarterSort) = CrossTabAxis(binding, definition.ColumnAxes[1].Field, ReportCrossTabGrouping.CalendarQuarter);
        double detailHeaderHeight = layout.HeaderHeight - hierarchy.ParentHeaderHeight;
        var blank = layout.ColumnLabel with { Appearance = default };
        string quarterLabel = $"=If(IsNothing({quarter}), Nothing, CStr({quarter}) & \"/\" & CStr({year}))";
        var columnMembers = new[] {
            Member(Header(blank, layout.HeaderHeight, string.Empty)),
            Member(Header(layout.ColumnLabel, layout.HeaderHeight, layout.TotalLabel)),
            Member(yearGroup, yearSort, Header(layout.ColumnLabel, hierarchy.ParentHeaderHeight, "=" + year, expression: true),
                new XElement(_ns + "TablixMembers",
                    Member(Header(layout.ColumnLabel, detailHeaderHeight, layout.TotalLabel)),
                    Member(quarterGroup, quarterSort, Header(layout.ColumnLabel, detailHeaderHeight, quarterLabel, expression: true))))
        };

        _positionedCalculatesNumbers = true;
        string source = FieldValue(binding, firstMeasure.Field);
        string count = $"Count({source})";
        string sum = $"Sum(If(IsNothing({source}), CDec(0), CDec({source})))";
        string sumValue = $"=If(IsNothing({sum}), CDec(0), {sum})";
        string averageValue = $"=If({count} = 0, CDec(0), CDec({sum}) / {count})";
        double[] widths = [measureLabelWidth, totalWidth, layout.ColumnWidth, layout.ColumnWidth];
        var body = new XElement(_ns + "TablixBody",
            new XElement(_ns + "TablixColumns", widths.Select(columnWidth =>
                new XElement(_ns + "TablixColumn", Size("Width", columnWidth, location, positive: true)))),
            new XElement(_ns + "TablixRows", Enumerable.Range(0, 3).Select(_ =>
                new XElement(_ns + "TablixRow", Size("Height", layout.RowHeight, location, positive: true),
                    new XElement(_ns + "TablixCells",
                        StackedCell(widths[0], labels: true), widths.Skip(1).Select(columnWidth => StackedCell(columnWidth, labels: false)))))));
        var corner = new XElement(_ns + "TablixCorner", new XElement(_ns + "TablixCornerRows",
            Enumerable.Range(0, 2).Select(_ => new XElement(_ns + "TablixCornerRow",
                Enumerable.Range(0, 2).Select(_ => new XElement(_ns + "TablixCornerCell",
                    MatrixCell(blank, layout.CellPadding, string.Empty, expression: false)))))));
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION", OfficeDiagnosticSeverity.Information,
            "The grouped RDL matrix retains both measures and the nested totals. The destination renderer controls wrapping, horizontal page splits, header repetition and text sort rules.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        var rectangle = new ReportRectangle(matrix.Rectangle.Left, headerHeight + matrix.Rectangle.Top, width, height);
        return (new XElement(_ns + "Tablix", new XAttribute("Name", AnonymousName("CrossTab")),
            body, Hierarchy("TablixRowHierarchy", rowMembers), Hierarchy("TablixColumnHierarchy", columnMembers), corner,
            new XElement(_ns + "DataSetName", definition.Dataset),
            new XElement(_ns + "RepeatRowHeaders", layout.RepeatRowLabels),
            new XElement(_ns + "RepeatColumnHeaders", true), WriteRectangle(rectangle, location)),
            Math.Max(bodyHeight, matrix.Rectangle.Top + height));

        XElement Member(params XElement[] content) => new(_ns + "TablixMember", content);

        XElement Header(ReportCrossTabCellStyle style, double size, string value, bool expression = false) =>
            new(_ns + "TablixHeader", Size("Size", size, location, positive: true), MatrixCell(style, layout.CellPadding, value, expression));

        XElement StackedCell(double columnWidth, bool labels) {
            var firstStyle = labels ? hierarchy.Measures[0].Label : hierarchy.Measures[0].Value;
            var secondStyle = labels ? hierarchy.Measures[1].Label : hierarchy.Measures[1].Value;
            var appearance = firstStyle.Appearance;
            if (appearance.Shadow || secondStyle.Appearance.Shadow || secondStyle.Appearance.Frame != appearance.Frame
                || secondStyle.Appearance.BorderRgb != appearance.BorderRgb || secondStyle.Appearance.HairlineFrame != appearance.HairlineFrame
                || secondStyle.Appearance.BackgroundRgb != appearance.BackgroundRgb) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_STYLE", location,
                    "Both stacked fields must share one border and fill.");
            }
            double padding = layout.CellPadding;
            double lineHeight = (layout.RowHeight - 2 * padding) / 2;
            var rectangleStyle = WritePositionedTextBoxStyle(appearance, default,
                appearance.BackgroundRgb is int fill ? Color(fill) : null);
            return new XElement(_ns + "TablixCell", new XElement(_ns + "CellContents",
                new XElement(_ns + "Rectangle", new XAttribute("Name", AnonymousName("MeasureStack")),
                    new XElement(_ns + "ReportItems",
                        MeasureTextbox(firstStyle, labels ? hierarchy.Measures[0].Caption : sumValue, padding),
                        MeasureTextbox(secondStyle, labels ? hierarchy.Measures[1].Caption : averageValue, padding + lineHeight)),
                    rectangleStyle)));

            XElement MeasureTextbox(ReportCrossTabCellStyle style, string value, double top) {
                var textbox = MatrixTextbox(style with { Appearance = style.Appearance with { Frame = false, BackgroundRgb = null } },
                    padding: 0, value, expression: !labels);
                textbox.Add(WriteRectangle(new ReportRectangle(padding, top, columnWidth - 2 * padding, lineHeight), location));
                return textbox;
            }
        }
    }
}
