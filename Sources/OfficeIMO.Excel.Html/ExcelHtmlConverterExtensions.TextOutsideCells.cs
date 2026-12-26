using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

public static partial class ExcelHtmlConverterExtensions {
    /// <summary>Lists the text of shapes and text boxes, which the cell table has no place for.</summary>
    private static void AppendShapeInventory(StringBuilder body, ExcelSheet sheet, ExportedRowWindow? rowWindow) {
        List<(string? Cell, string Name, string Text)> shapes = sheet.GetShapeTexts()
            .Where(shape => rowWindow == null || shape.Cell != null && rowWindow.Value.ContainsCellReference(shape.Cell)).ToList();
        if (shapes.Count == 0) return;
        body.Append("<section class=\"officeimo-feature officeimo-shapes\"><h3>Shapes</h3><ul class=\"officeimo-feature-list\">");
        foreach ((string? cell, string name, string text) in shapes) {
            body.Append("<li class=\"officeimo-feature-item\"");
            if (cell != null) body.Append(" data-officeimo-cell=\"").Append(OfficeHtmlText.EscapeAttribute(cell)).Append('"');
            body.Append('>');
            if (name.Length > 0) body.Append("<span class=\"officeimo-feature-label\">").Append(OfficeHtmlText.Escape(name)).Append("</span>");
            AppendLines(body, text);
            body.Append("</li>");
        }
        body.Append("</ul></section>");
    }

    private static void AppendHeaderFooterInventory(StringBuilder body, ExcelSheet sheet) {
        IReadOnlyList<(bool Footer, string Text)> lines = sheet.GetHeaderFooterTexts();
        if (lines.Count == 0) return;
        body.Append("<section class=\"officeimo-feature officeimo-headers-footers\"><h3>Headers and footers</h3><ul class=\"officeimo-feature-list\">");
        foreach ((bool footer, string text) in lines) {
            body.Append("<li class=\"officeimo-feature-item\"><span class=\"officeimo-feature-label\">")
                .Append(footer ? "Footer" : "Header").Append("</span>");
            AppendLines(body, text);
            body.Append("</li>");
        }
        body.Append("</ul></section>");
    }

    private static bool HasHeaderFooterPictures(ExcelSheet? sheet) =>
        sheet?.GetHeaderFooter() is { } info && (info.HeaderHasPicturePlaceholder || info.FooterHasPicturePlaceholder);

    private static void AppendLines(StringBuilder body, string text) {
        foreach (string line in text.Split('\n')) {
            if (!string.IsNullOrWhiteSpace(line)) body.Append("<p>").Append(OfficeHtmlText.Escape(line.TrimEnd('\r'))).Append("</p>");
        }
    }

    private static void ReportTextNotShown(ExcelSheet sheet, IList<HtmlDiagnostic> diagnostics, Func<int, bool>? includesRow = null) {
        int formulas = sheet.CountFormulasWithoutResult(includesRow);
        if (formulas > 0) ReportOmission(diagnostics, "excel:sheet:" + sheet.Name + ":formulas", formulas.ToString(CultureInfo.InvariantCulture)
            + " formula(s) on worksheet '" + sheet.Name + "' were saved without a result, so their values are missing. Calculate and save the workbook to include them.");
        int controls = sheet.CountFormControls();
        if (controls > 0) ReportOmission(diagnostics, "excel:sheet:" + sheet.Name + ":controls", controls.ToString(CultureInfo.InvariantCulture)
            + " form or ActiveX control(s) on worksheet '" + sheet.Name + "' are not shown, including their captions.");
    }

    private static void ReportChartSheets(ExcelDocument workbook, IList<HtmlDiagnostic> diagnostics) {
        foreach (ExcelChartSheet chartSheet in workbook.ChartSheets)
            ReportOmission(diagnostics, "excel:sheet:" + chartSheet.Name, "Chart sheet '" + chartSheet.Name + "' is not included in the HTML.");
    }

    private static void ReportOmission(IList<HtmlDiagnostic> diagnostics, string source, string message) =>
        diagnostics.Add(new HtmlDiagnostic("OfficeIMO.Excel.Html", HtmlConversionDiagnosticCodes.ContentOmitted, message,
            OfficeDiagnosticSeverity.Warning, source, lossKind: OfficeConversionLossKind.Omission));

    /// <summary>The text a cell shows: its stored text with the words its number format adds.</summary>
    private static string ApplyTextFormat(string text, ExcelNativeCellValueInfo? value, string? formatCode) =>
        text.Length > 0 && !ExcelFormulaShape.IsErrorLiteral(text) && value?.Kind is ExcelCellValueKind.Text or ExcelCellValueKind.Formula
            && value.OpenXmlType is ExcelCellValueType.SharedString or ExcelCellValueType.InlineString or ExcelCellValueType.String
            && OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.AddsTextLiterals(formatCode)
            ? OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatTextValue(text, formatCode) : text;
}
