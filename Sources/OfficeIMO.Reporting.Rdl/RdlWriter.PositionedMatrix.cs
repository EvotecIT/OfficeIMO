using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private (XElement Element, double Height) WritePositionedMatrix(ReportCrossTabItem matrix, double availableWidth,
        double bodyHeight, double headerHeight, PositionedBinding binding) {
        const string location = "Crystal cross-tab";
        var definition = matrix.Definition;
        var layout = matrix.Layout;
        if (layout.Displays is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_DISPLAY", location,
                "The editable matrix cannot preserve the cell display formulas.");
        }
        if (layout.Hierarchy is { } hierarchy) {
            return WritePositionedGroupedMatrix(matrix, hierarchy, availableWidth, bodyHeight, headerHeight, binding);
        }
        if (definition.Dataset != binding.Dataset.Name ||
            binding.Dataset.FieldTypes?.TryGetValue(definition.ValueField, out Type? valueType) != true ||
            (definition.Floating ? valueType != typeof(double) : valueType != typeof(decimal) && valueType != typeof(int))) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_FIELDS", location,
                "The cross-tab requires an axis pair and a correctly typed sum field in the exported dataset.");
        }

        int rows = layout.ShowColumnTotals ? 2 : 1;
        int columns = layout.ShowRowTotals ? 2 : 1;
        double totalWidth = layout.RowTotalWidth ?? layout.ColumnWidth;
        double width = layout.LabelWidth + layout.ColumnWidth + (layout.ShowRowTotals ? totalWidth : 0);
        double height = layout.HeaderHeight + rows * layout.RowHeight;
        if (matrix.Rectangle.Left + width > availableWidth + 0.001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_SIZE", location,
                "The cross-tab template exceeds the printable report width.");
        }

        var rowMembers = MatrixAxis(binding, definition.RowField, layout.RowLabel, layout.LabelWidth,
            layout.ShowColumnTotals, layout.ColumnTotalsFirst, layout.TotalLabel, layout.CellPadding, ReportCrossTabGrouping.FieldValue);
        var columnMembers = MatrixAxis(binding, definition.ColumnField, layout.ColumnLabel, layout.HeaderHeight,
            layout.ShowRowTotals, layout.RowTotalsFirst, layout.TotalLabel, layout.CellPadding, definition.ColumnGrouping);
        // The intersecting row and column members scope each cell, including the static total members.
        string value = CrossTabSum(binding, definition);
        var body = new XElement(_ns + "TablixBody",
            new XElement(_ns + "TablixColumns", Enumerable.Range(0, columns).Select(index =>
                new XElement(_ns + "TablixColumn",
                    Size("Width", layout.ShowRowTotals && index == (layout.RowTotalsFirst ? 0 : 1) ? totalWidth : layout.ColumnWidth,
                        location, positive: true)))),
            new XElement(_ns + "TablixRows", Enumerable.Range(0, rows).Select(_ =>
                new XElement(_ns + "TablixRow", Size("Height", layout.RowHeight, location, positive: true),
                    new XElement(_ns + "TablixCells", Enumerable.Range(0, columns).Select(_ =>
                        new XElement(_ns + "TablixCell", MatrixCell(layout.Value, layout.CellPadding, value, expression: true))))))));
        var corner = new XElement(_ns + "TablixCorner", new XElement(_ns + "TablixCornerRows",
            new XElement(_ns + "TablixCornerRow", new XElement(_ns + "TablixCornerCell",
                MatrixCell(layout.ColumnLabel with { Appearance = default, NumberFormat = null }, layout.CellPadding, string.Empty, expression: false)))));
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION", OfficeDiagnosticSeverity.Information,
            "The RDL matrix uses the destination renderer's page breaks, header repetition and text sort rules. The matrix can consume trailing body whitespace as it expands.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        var rectangle = new ReportRectangle(matrix.Rectangle.Left, headerHeight + matrix.Rectangle.Top, width, height);
        return (new XElement(_ns + "Tablix", new XAttribute("Name", AnonymousName("CrossTab")),
            body, Hierarchy("TablixRowHierarchy", rowMembers), Hierarchy("TablixColumnHierarchy", columnMembers), corner,
            new XElement(_ns + "DataSetName", definition.Dataset),
            new XElement(_ns + "RepeatRowHeaders", layout.RepeatRowLabels),
            new XElement(_ns + "RepeatColumnHeaders", true), WriteRectangle(rectangle, location)),
            Math.Max(bodyHeight, matrix.Rectangle.Top + height));
    }

    private (XElement? Element, double Height) WriteCrossTabPageHeader(ReportCrossTabPageHeader header,
        PositionedBinding binding, double width, double top, double bodyCapacity) {
        const string location = "Crystal cross-tab page header";
        if (header.TrailingSpace is not null) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_BLANK_BANDS", OfficeDiagnosticSeverity.Warning,
                "The editable matrix omits the blank detail for each record and the trailing report footer space.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
        if (header.Items.All(item => item is ReportPositionedBandItem { Items.Count: 0, CanReserveHeight: true,
                HasSectionSuppression: false, Background: null, BackgroundRgb: null, UnderlaysFollowing: false,
                PageBreakBefore: ReportPageBreak.None, RestartPageNumberAfter: false, PrintAtPageBottom: false })) {
            double blankHeight = header.Gap + header.Items.Sum(BandHeight);
            if (!(header.Gap >= 0 && blankHeight <= bodyCapacity + .001)) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER_SIZE", location,
                    "The blank page header and its offset exceed the usable RDL page body height.");
            }
            return (null, blankHeight);
        }
        if (header.Items.Count != 1 || header.Items[0] is not ReportPositionedBandItem { Items.Count: 1 } band ||
            band.Items[0] is not ReportTextItem { Alignment: ReportTextAlignment.Left, UsesPageScope: false,
                Runs.Count: 1, HasTextConditions: false, Grows: false } date ||
            date.Runs[0].Definition is not ReportExpressionDefinition.PrintDate { AsText: false } ||
            date.Appearance is { Frame: true } or { Shadow: true } or { BackgroundRgb: not null } ||
            date.Decoration.Top != ReportLineStyle.None || date.Decoration.Bottom != ReportLineStyle.None ||
            date.Rectangle.Left < 0 || date.Rectangle.Left + date.Rectangle.Width > width + .001 ||
            date.Rectangle.Top < 0 || date.Rectangle.Top + date.Rectangle.Height > band.Rectangle.Height + .001 ||
            !band.CanReserveHeight || band.HasSectionSuppression || band.Background is not null || band.BackgroundRgb is not null ||
            band.PageBreakBefore != ReportPageBreak.None || band.RestartPageNumberAfter || band.PrintAtPageBottom) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER", location,
                "Only a fixed unframed print date aligned to the left can be placed after the editable matrix.");
        }
        double height = header.Gap + BandHeight(band);
        if (!(header.Gap >= 0 && height <= bodyCapacity + .001)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER_SIZE", location,
                "The fixed print date band and its offset exceed the usable RDL page body height.");
        }

        var bounds = date.Rectangle with { Top = top + header.Gap + date.Rectangle.Top, Width = width - date.Rectangle.Left };
        var textbox = WritePositionedText(date, bounds, binding, PositionedScope.Report, allowGrowth: false, blankObjects: null);
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER", OfficeDiagnosticSeverity.Information,
            "The print date follows the editable matrix once. Its text box extends to the right margin for font differences. " +
            "The RDL renderer controls page breaks, and the conversion omits the blank report footer spacing.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        return (textbox, height);
    }

    private IReadOnlyList<XElement> MatrixAxis(PositionedBinding binding, string fieldName, ReportCrossTabCellStyle style,
        double size, bool showTotal, bool totalFirst, string totalLabel, double padding, ReportCrossTabGrouping grouping) {
        var (field, group, sort) = CrossTabAxis(binding, fieldName, grouping);
        var member = new XElement(_ns + "TablixMember", group, sort, Header("=" + field, expression: true));
        if (!showTotal) return [member];
        var total = new XElement(_ns + "TablixMember", Header(totalLabel, expression: false));
        return totalFirst ? [total, member] : [member, total];

        XElement Header(string value, bool expression) => new(_ns + "TablixHeader",
            Size("Size", size, fieldName, positive: true),
            MatrixCell(expression ? style : style with { NumberFormat = null }, padding, value, expression));
    }

    private (string Field, XElement Group, XElement Sort) CrossTabAxis(PositionedBinding binding, string fieldName,
        ReportCrossTabGrouping grouping = ReportCrossTabGrouping.FieldValue) {
        if (binding.Dataset.FieldTypes?.TryGetValue(fieldName, out Type? type) != true || !(grouping switch {
            ReportCrossTabGrouping.FieldValue => type == typeof(string) || type == typeof(int),
            ReportCrossTabGrouping.CalendarYear or ReportCrossTabGrouping.CalendarQuarter or ReportCrossTabGrouping.CalendarMonth => type == typeof(DateTime),
            _ => false
        })) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_FIELDS", fieldName,
                "The cross-tab axis field type does not match its grouping.");
        }
        string field = FieldValue(binding, fieldName);
        field = grouping switch {
            ReportCrossTabGrouping.CalendarYear => $"If(IsNothing({field}), CType(Nothing, Object), CObj(CDate({field}).Year))",
            ReportCrossTabGrouping.CalendarQuarter =>
                $"If(IsNothing({field}), CType(Nothing, Object), CObj(1 + ((CDate({field}).Month - 1) \\ 3)))",
            ReportCrossTabGrouping.CalendarMonth =>
                $"If(IsNothing({field}), CType(Nothing, Object), CObj(New System.DateTime(CDate({field}).Year, CDate({field}).Month, 1)))",
            _ => field
        };
        // An invariant key keeps distinct text values separate even when the renderer's collation treats them as equal.
        string key = type == typeof(string) ? PositionedOrdinalTextKey(field) : field;
        return (field, new XElement(_ns + "Group", new XAttribute("Name", AnonymousName("CrossTabGroup")),
                new XElement(_ns + "GroupExpressions", new XElement(_ns + "GroupExpression", "=" + key))),
            new XElement(_ns + "SortExpressions", Sort(field), key == field ? null : Sort(key)));
        XElement Sort(string value) => new(_ns + "SortExpression", new XElement(_ns + "Value", "=" + value));
    }

    private string CrossTabSum(PositionedBinding binding, ReportCrossTab definition) {
        _positionedCalculatesNumbers = true;
        _positionedFloatingSummaries |= definition.Floating;
        string coerce = definition.Floating ? "CDbl" : "CDec";
        string sum = $"Sum({coerce}({FieldValue(binding, definition.ValueField)}))";
        return $"=If(IsNothing({sum}), {coerce}(0), {sum})";
    }

    private XElement MatrixCell(ReportCrossTabCellStyle style, double padding, string value, bool expression) =>
        new(_ns + "CellContents", MatrixTextbox(style, padding, value, expression));

    private XElement MatrixTextbox(ReportCrossTabCellStyle style, double padding, string value, bool expression) {
        _token.ThrowIfCancellationRequested();
        string name = AnonymousName("Textbox");
        if (!(style.FontSize >= 1 && style.FontSize <= 200) || style.Appearance.Shadow) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CROSS_TAB_STYLE", name,
                "The cross-tab cell appearance has no qualified RDL translation.");
        }
        bool formatsMonth = style.NumberFormat == ReportCrossTab.CalendarMonthDateFormat;
        _positionedFormatsDates |= formatsMonth;
        _positionedFormatsNumbers |= style.NumberFormat is not null && !formatsMonth;
        var run = new XElement(_ns + "TextRun",
            new XElement(_ns + "Value", expression ? null : new XAttribute("EvaluationMode", "Constant"), value),
            WritePositionedFont(style.FontSize, style.Bold, style.Appearance, false, style.NumberFormat, name,
                style.Appearance.TextRgb is int ink ? Color(ink) : null, style.NumberCulture));
        var boxStyle = WritePositionedTextBoxStyle(style.Appearance, default,
            style.Appearance.BackgroundRgb is int fill ? Color(fill) : null) ?? new XElement(_ns + "Style");
        boxStyle.Add(Size("PaddingLeft", padding, name), Size("PaddingRight", padding, name),
            Size("PaddingTop", padding, name), Size("PaddingBottom", padding, name));
        return new XElement(_ns + "Textbox", new XAttribute("Name", name),
            new XElement(_ns + "Paragraphs", WritePositionedParagraph(new[] { run }, style.Alignment)),
            new XElement(_ns + "CanGrow", false), boxStyle);
    }
}
