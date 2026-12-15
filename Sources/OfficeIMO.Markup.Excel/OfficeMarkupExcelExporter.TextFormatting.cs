using OfficeIMO.Excel;

namespace OfficeIMO.Markup.Excel;

internal sealed partial class OfficeMarkupExcelExporter {
    private static void ApplyTextFormatting(
        ExcelSheet sheet,
        int row,
        int column,
        IDictionary<string, string> attributes) {
        var fontColor = GetAttribute(attributes,
            "color", "font-color", "fontColor", "text-color", "textColor", "textcolor");
        if (!string.IsNullOrWhiteSpace(fontColor)) {
            sheet.Cell(row, column).Color(OfficeColor.Parse(fontColor!));
        }

        var fontName = GetAttribute(attributes, "font", "font-name", "fontName", "font-family", "fontFamily");
        if (!string.IsNullOrWhiteSpace(fontName)) {
            sheet.Cell(row, column).FontFamily(fontName!);
        }

        var fontSize = GetAttribute(attributes, "font-size", "fontSize", "fontsize", "size");
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse((fontSize ?? string.Empty).Replace("pt", string.Empty), NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedFontSize) && parsedFontSize > 0D) {
            sheet.Cell(row, column).FontSize(global::OfficeIMO.OfficeLength.Points(parsedFontSize));
        }

        var bold = GetAttribute(attributes, "bold");
        if (TryParseBoolean(bold, out bool parsedBold)) {
            sheet.Cell(row, column).Bold(parsedBold);
        }

        var italic = GetAttribute(attributes, "italic");
        if (TryParseBoolean(italic, out bool parsedItalic)) {
            sheet.Cell(row, column).Italic(parsedItalic);
        }

        var underline = GetAttribute(attributes, "underline", "underline-style", "underlineStyle");
        if (TryParseUnderline(underline, out OfficeTextDecorationStyle underlineStyle)) {
            sheet.Cell(row, column).Underline(underlineStyle);
        }

        var strike = GetAttribute(attributes, "strike", "strikethrough", "strike-through");
        if (TryParseBoolean(strike, out bool parsedStrike)) {
            sheet.Cell(row, column).Strikethrough(parsedStrike);
        }

        var baseline = GetAttribute(attributes, "baseline", "script");
        if (TryParseTextBaseline(baseline, out OfficeTextBaseline textBaseline)) {
            sheet.Cell(row, column).VerticalTextAlignment(textBaseline);
        }

        var textCase = GetAttribute(attributes, "text-case", "textCase", "case");
        if (TryParseTextCase(textCase, out OfficeTextCase parsedTextCase)) {
            sheet.Cell(row, column).TransformTextCase(parsedTextCase, CultureInfo.InvariantCulture);
        }
    }

    private static bool TryParseBoolean(string? value, out bool result) {
        if (string.IsNullOrWhiteSpace(value)) {
            result = false;
            return false;
        }

        switch (Normalize(value!)) {
            case "true": case "yes": case "on": case "1": result = true; return true;
            case "false": case "no": case "off": case "0": result = false; return true;
            default: result = false; return false;
        }
    }

    private static bool TryParseUnderline(string? value, out OfficeTextDecorationStyle style) {
        if (TryParseBoolean(value, out bool enabled)) {
            style = enabled ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
            return true;
        }

        switch (Normalize(value ?? string.Empty)) {
            case "single": case "solid": style = OfficeTextDecorationStyle.Single; return true;
            case "double": style = OfficeTextDecorationStyle.Double; return true;
            case "singleaccounting": case "accounting": style = OfficeTextDecorationStyle.SingleAccounting; return true;
            case "doubleaccounting": style = OfficeTextDecorationStyle.DoubleAccounting; return true;
            case "none": style = OfficeTextDecorationStyle.None; return true;
            default: style = OfficeTextDecorationStyle.None; return false;
        }
    }

    private static bool TryParseTextBaseline(string? value, out OfficeTextBaseline alignment) {
        switch (Normalize(value ?? string.Empty)) {
            case "normal": case "baseline": case "none": alignment = OfficeTextBaseline.Normal; return true;
            case "sup": case "super": case "superscript": alignment = OfficeTextBaseline.Superscript; return true;
            case "sub": case "subscript": alignment = OfficeTextBaseline.Subscript; return true;
            default: alignment = OfficeTextBaseline.Normal; return false;
        }
    }

    private static bool TryParseTextCase(string? value, out OfficeTextCase textCase) {
        switch (Normalize(value ?? string.Empty)) {
            case "none": case "preserve": textCase = OfficeTextCase.None; return true;
            case "upper": case "uppercase": textCase = OfficeTextCase.Uppercase; return true;
            case "lower": case "lowercase": textCase = OfficeTextCase.Lowercase; return true;
            case "title": case "titlecase": textCase = OfficeTextCase.TitleCase; return true;
            case "sentence": case "sentencecase": textCase = OfficeTextCase.SentenceCase; return true;
            case "toggle": case "togglecase": textCase = OfficeTextCase.ToggleCase; return true;
            case "capitalize": case "capitalise": textCase = OfficeTextCase.Capitalize; return true;
            default: textCase = OfficeTextCase.None; return false;
        }
    }
}
