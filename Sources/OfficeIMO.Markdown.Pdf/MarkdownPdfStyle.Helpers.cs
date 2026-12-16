using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

public sealed partial class MarkdownPdfStyle {
    private static PdfCore.PdfTableStyle TechnicalTable() {
        PdfCore.PdfTableStyle style = MarkdownTable(PdfCore.PdfTableStyles.Light(), 9.75, 9.75, 1.2, 6, 5, 6, 10);
        style.HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(15, 23, 42);
        style.HeaderTextColor = global::OfficeIMO.OfficeColor.White;
        style.BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252);
        style.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(203, 213, 225);
        style.RowSeparatorColor = global::OfficeIMO.OfficeColor.FromRgb(226, 232, 240);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.45);
        style.HeaderSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0.75);
        return style;
    }

    private static PdfCore.PdfTableStyle GitHubTable() {
        PdfCore.PdfTableStyle style = MarkdownTable(PdfCore.PdfTableStyles.Light(), 10, 10, 1.22, 6, 5, 6, 10);
        style.HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(246, 248, 250);
        style.HeaderTextColor = global::OfficeIMO.OfficeColor.FromRgb(36, 41, 47);
        style.TextColor = global::OfficeIMO.OfficeColor.FromRgb(36, 41, 47);
        style.BandedRowFill = null;
        style.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(208, 215, 222);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5);
        return style;
    }

    private static PdfCore.PdfTableStyle CompactTable() {
        PdfCore.PdfTableStyle style = MarkdownTable(PdfCore.PdfTableStyles.ListTable1Light(), 9, 9, 1.12, 4, 3, 4, 7);
        style.RowSeparatorColor = global::OfficeIMO.OfficeColor.FromRgb(226, 232, 240);
        return style;
    }

    private static PdfCore.PdfTableStyle ReportTable() {
        PdfCore.PdfTableStyle style = MarkdownTable(PdfCore.PdfTableStyles.Light(), 9.25, 9.25, 1.18, 5, 4, 6, 10);
        style.HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175);
        style.HeaderTextColor = global::OfficeIMO.OfficeColor.White;
        style.BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(239, 246, 255);
        style.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(191, 219, 254);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0.45);
        return style;
    }

    private static PdfCore.PdfTableStyle FrontMatterTable() {
        PdfCore.PdfTableStyle style = MarkdownTable(PdfCore.PdfTableStyles.Minimal(), 10, 10, 1.18, 6, 5, 0, 10);
        style.HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(241, 245, 249);
        style.HeaderTextColor = global::OfficeIMO.OfficeColor.FromRgb(15, 23, 42);
        style.BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252);
        style.BorderColor = global::OfficeIMO.OfficeColor.FromRgb(226, 232, 240);
        return style;
    }

    private static PdfCore.PdfTableStyle MarkdownTable(PdfCore.PdfTableStyle style, double fontSize, double headerFontSize, double lineHeight, double paddingX, double paddingY, double spacingBefore, double spacingAfter) {
        style.FontSize = global::OfficeIMO.OfficeLength.Points(fontSize);
        style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(headerFontSize);
        style.LineHeight = lineHeight;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(paddingX);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(paddingX);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter);
        style.AutoFitColumns = true;
        return style;
    }

    private static PdfCore.PdfTableStyle DefinitionTable(int borderR, int borderG, int borderB, double borderWidth, double paddingX, double paddingY) {
        PdfCore.PdfTableStyle style = PdfCore.PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(paddingX);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(paddingX);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.BorderColor = Color(borderR, borderG, borderB);
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(borderWidth);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(3);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(8);
        return style;
    }

    private static PdfCore.PdfTableStyle ChecklistTable(int borderR, int borderG, int borderB, int textR, int textG, int textB, double fontSize, double paddingY) {
        PdfCore.PdfTableStyle style = PdfCore.PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.RepeatHeaderRowCount = 0;
        style.BorderColor = null;
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0);
        style.BandedRowFill = null;
        style.RowSeparatorColor = Color(borderR, borderG, borderB);
        style.RowSeparatorWidth = global::OfficeIMO.OfficeLength.Points(0.35);
        style.TextColor = Color(textR, textG, textB);
        style.FontSize = global::OfficeIMO.OfficeLength.Points(fontSize);
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(3);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(3);
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(paddingY);
        style.ColumnWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20D), null };
        style.Alignments = new System.Collections.Generic.List<global::OfficeIMO.OfficeAlignment> { global::OfficeIMO.OfficeAlignment.Center, global::OfficeIMO.OfficeAlignment.Left };
        style.VerticalAlignments = new System.Collections.Generic.List<global::OfficeIMO.OfficeTextVerticalAlignment> { global::OfficeIMO.OfficeTextVerticalAlignment.Top, global::OfficeIMO.OfficeTextVerticalAlignment.Top };
        style.BodyColumnFills = new System.Collections.Generic.List<global::OfficeIMO.OfficeColor?> { null, null };
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(3);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(8);
        return style;
    }

    private static PdfCore.PdfPanelStyle Panel(int backgroundR, int backgroundG, int backgroundB, int borderR, int borderG, int borderB, double borderWidth, double paddingX, double paddingY, double spacingBefore, double spacingAfter) => new PdfCore.PdfPanelStyle {
        Background = Color(backgroundR, backgroundG, backgroundB),
        BorderColor = Color(borderR, borderG, borderB),
        BorderWidth = global::OfficeIMO.OfficeLength.Points(borderWidth),
        Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(paddingX), global::OfficeIMO.OfficeLength.Points(paddingY), global::OfficeIMO.OfficeLength.Points(paddingX), global::OfficeIMO.OfficeLength.Points(paddingY)),
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore),
        SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter),
        KeepTogether = false
    };

    private static PdfCore.PdfPanelStyle PanelWithLeftRule(int backgroundR, int backgroundG, int backgroundB, int borderR, int borderG, int borderB, int leftR, int leftG, int leftB, double borderWidth, double leftWidth, double paddingX, double paddingY, double spacingBefore, double spacingAfter) {
        PdfCore.PdfPanelStyle style = Panel(backgroundR, backgroundG, backgroundB, borderR, borderG, borderB, borderWidth, paddingX, paddingY, spacingBefore, spacingAfter);
        style.LeftBorder = new PdfCore.PdfPanelBorder {
            Color = Color(leftR, leftG, leftB),
            Width = global::OfficeIMO.OfficeLength.Points(leftWidth)
        };
        return style;
    }

    private static global::OfficeIMO.OfficeColor GetCalloutColor(string? kind) {
        string normalized = (kind ?? string.Empty).Trim().ToLowerInvariant();
        switch (normalized) {
            case "warning":
            case "warn":
            case "caution":
            case "attention":
                return global::OfficeIMO.OfficeColor.FromRgb(217, 119, 6);
            case "danger":
            case "error":
            case "failure":
                return global::OfficeIMO.OfficeColor.FromRgb(220, 38, 38);
            case "success":
            case "check":
            case "done":
                return global::OfficeIMO.OfficeColor.FromRgb(22, 163, 74);
            case "tip":
            case "hint":
                return global::OfficeIMO.OfficeColor.FromRgb(14, 165, 233);
            case "important":
                return global::OfficeIMO.OfficeColor.FromRgb(124, 58, 237);
            default:
                return global::OfficeIMO.OfficeColor.FromRgb(37, 99, 235);
        }
    }

    private static global::OfficeIMO.OfficeColor Color(int r, int g, int b) => global::OfficeIMO.OfficeColor.FromRgb((byte)r, (byte)g, (byte)b);

    private static global::OfficeIMO.OfficeLength? ValidateOptionalPositive(global::OfficeIMO.OfficeLength? value, string propertyName) {
        if (value.HasValue && value.Value <= global::OfficeIMO.OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(propertyName, "Markdown PDF visual theme sizes must be positive finite values.");
        }

        return value;
    }

}
