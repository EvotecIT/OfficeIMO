using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private enum ExcelValueProjectionStatus {
        Exact,
        Approximated,
        Invalid,
        TimeZoneNormalized
    }

    private static bool SetOdsValue(OdsCell target, object? value) {
        if (value == null) return true;
        if (value is string text) target.Text(text);
        else if (value is bool boolean) target.Boolean(boolean);
        else if (value is decimal decimalValue) target.Decimal(decimalValue);
        else if (value is DateTime dateTime) target.Date(dateTime);
        else if (value is DateTimeOffset dateTimeOffset) target.DateTime(dateTimeOffset);
        else if (value is TimeSpan timeSpan) target.Duration(timeSpan);
        else if (IsNumeric(value)) target.Number(OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(value, CultureInfo.InvariantCulture));
        else { target.Text(Convert.ToString(value, CultureInfo.InvariantCulture)); return false; }
        return true;
    }

    private static ExcelValueProjectionStatus SetExcelValue(ExcelCell target, OdsCellRun source) {
        OdsCellValue value = source.Value;
        try {
            // A formula can also end with text that reads like an error. LibreOffice marks the real ones.
            bool canBeError = value is { Kind: OdsCellValueKind.String } ? value.LexicalValue.Length == 0 || source.IsMarkedAsError
                : !string.IsNullOrWhiteSpace(source.Formula);
            if (canBeError && TryGetExcelError(value, out string error)) {
                target.SetError(error);
                return error == value.DisplayText ? ExcelValueProjectionStatus.Exact : ExcelValueProjectionStatus.Approximated;
            }
            switch (value.Kind) {
                case OdsCellValueKind.Empty: return ExcelValueProjectionStatus.Exact;
                case OdsCellValueKind.String: target.Value(value.LexicalValue); return ExcelValueProjectionStatus.Exact;
                case OdsCellValueKind.Number:
                case OdsCellValueKind.Percentage:
                case OdsCellValueKind.Currency:
                    double number = value.AsDouble();
                    if (double.IsNaN(number) || double.IsInfinity(number)) throw new OverflowException();
                    target.Value(number);
                    // Excel calculates with doubles, as the applications that write ODS do. Longer whole numbers lose digits.
                    return Math.Abs(number) >= 9007199254740992D && Digits(value.LexicalValue) is var digits &&
                        digits != Digits(number.ToString("R", CultureInfo.InvariantCulture)) && digits != Digits(number.ToString("G17", CultureInfo.InvariantCulture))
                        ? ExcelValueProjectionStatus.Approximated : ExcelValueProjectionStatus.Exact;
                case OdsCellValueKind.Boolean: target.Value(value.AsBoolean()); return ExcelValueProjectionStatus.Exact;
                case OdsCellValueKind.Date:
                    DateTimeOffset dateTime = value.AsDateTimeOffset();
                    bool hasTimeZone = HasExplicitTimeZone(value.LexicalValue);
                    target.Value(hasTimeZone ? dateTime.UtcDateTime : dateTime.DateTime);
                    return hasTimeZone
                        ? ExcelValueProjectionStatus.TimeZoneNormalized
                        : ExcelValueProjectionStatus.Exact;
                case OdsCellValueKind.Time: target.Value(value.AsTimeSpan()); return ExcelValueProjectionStatus.Exact;
                default: target.Value(value.ToString()); return ExcelValueProjectionStatus.Invalid;
            }
        } catch (FormatException) {
            target.Value(value.ToString());
            return ExcelValueProjectionStatus.Invalid;
        } catch (OverflowException) {
            target.Value(value.ToString());
            return ExcelValueProjectionStatus.Invalid;
        }
    }

    /// <summary>The digits of a number without its sign, decimal point, exponent and outer zeros.</summary>
    private static string Digits(string number) =>
        new string(number.TakeWhile(static character => character is not ('e' or 'E')).Where(static character => character is >= '0' and <= '9').ToArray()).Trim('0');

    /// <summary>Reads the error a formula ended with, which ODS only keeps as the text the cell shows.</summary>
    private static bool TryGetExcelError(OdsCellValue value, out string error) {
        error = value.DisplayText;
        if (error is "#N/A" or "#DIV/0!" or "#VALUE!" or "#REF!" or "#NAME?" or "#NUM!" or "#NULL!") return true;
        // Excel has no counterpart for the numbered errors of other applications.
        if (value.Kind != OdsCellValueKind.String || value.LexicalValue.Length > 0
            || !error.StartsWith("Err:", StringComparison.Ordinal)) return false;
        error = "#VALUE!";
        return true;
    }

    private static bool HasExplicitTimeZone(string lexical) {
        if (lexical.EndsWith("Z", StringComparison.OrdinalIgnoreCase)) return true;
        int length = lexical.Length;
        return length >= 6 && (lexical[length - 6] == '+' || lexical[length - 6] == '-') &&
            lexical[length - 3] == ':' &&
            char.IsDigit(lexical[length - 5]) && char.IsDigit(lexical[length - 4]) &&
            char.IsDigit(lexical[length - 2]) && char.IsDigit(lexical[length - 1]);
    }

    private static void ApplyExcelStyle(OdsDocument document, OdsCell target, ExcelCellStyleInfo style,
        IDictionary<uint, string> dataStyles, IDictionary<uint, string?> textStyles, string? text, ref int unsupported) {
        OdfStyle targetStyle = target.EnsureStyle();
        targetStyle.Bold = style.Bold;
        targetStyle.Italic = style.Italic;
        OfficeTextDecorationStyle? underlineStyle = style.UnderlineStyle;
        bool underlined = underlineStyle.HasValue
            ? underlineStyle.Value != OfficeTextDecorationStyle.None
            : style.Underline;
        if (underlined) {
            targetStyle.Underline = true;
            targetStyle.NativeUnderlineStyle = OdfTextDecorationStyle.Solid;
            targetStyle.NativeUnderlineType = underlineStyle is OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.DoubleAccounting
                ? OdfTextDecorationType.Double
                : OdfTextDecorationType.Single;
            if (underlineStyle is OfficeTextDecorationStyle.SingleAccounting or OfficeTextDecorationStyle.DoubleAccounting) unsupported++;
        }
        if (style.Strikethrough) {
            targetStyle.Strikethrough = true;
            targetStyle.NativeLineThroughStyle = OdfTextDecorationStyle.Solid;
            targetStyle.NativeLineThroughType = OdfTextDecorationType.Single;
        }
        targetStyle.Baseline = style.Baseline switch {
            OfficeTextBaseline.Superscript => OfficeTextBaseline.Superscript,
            OfficeTextBaseline.Subscript => OfficeTextBaseline.Subscript,
            OfficeTextBaseline.Normal => OfficeTextBaseline.Normal,
            _ => null
        };
        if (style.FontSize.HasValue) targetStyle.FontSize = style.FontSize.Value;
        if (!string.IsNullOrWhiteSpace(style.FontFamily)) targetStyle.FontFamily = style.FontFamily;
        if (!string.IsNullOrWhiteSpace(style.FontColorHex)) targetStyle.Color = OfficeColor.Parse(style.FontColorHex!);
        if (!string.IsNullOrWhiteSpace(style.FillColorHex)) targetStyle.BackgroundColor = OfficeColor.Parse(style.FillColorHex!);
        string? horizontal = ToOdfHorizontalAlignment(style.HorizontalAlignmentToken);
        if (horizontal != null) targetStyle.TextAlign = horizontal;
        string? vertical = ToOdfVerticalAlignment(style.VerticalAlignmentToken);
        if (vertical != null) targetStyle.CellVerticalAlign = vertical;
        if (style.WrapText) targetStyle.CellWrapOption = "wrap";
        string? formatCode = GetNumberFormatCode(style);
        if (!string.IsNullOrEmpty(text) && AddTextStyle(document, style, textStyles) is string textStyle) {
            targetStyle.DataStyleName = textStyle;
            target.ShowStringAs(SpreadsheetNumberFormatDisplay.FormatTextValue(text!, formatCode));
        } else if (!string.IsNullOrWhiteSpace(formatCode) && formatCode != "General") {
            if (!dataStyles.TryGetValue(style.StyleIndex, out string? name)) {
                name = "xlData" + style.StyleIndex.ToString(CultureInfo.InvariantCulture);
                SpreadsheetNumberFormatSyntax format = SpreadsheetNumberFormatSyntax.Parse(formatCode!);
                bool timeOnly = IsTimeOnly(format);
                bool literalsKept = false;
                if (style.IsDateLike) {
                    literalsKept = WriteDateTimeParts(timeOnly ? document.AddTimeStyle(name) : document.AddDateStyle(name), format);
                } else if (format.IsPercentage) {
                    document.AddPercentageStyle(name, format.DecimalPlaces, format.UsesGrouping);
                } else if (!string.IsNullOrWhiteSpace(format.CurrencySymbol)) {
                    document.AddCurrencyStyle(name, format.CurrencySymbol!, format.DecimalPlaces, format.UsesGrouping);
                } else {
                    literalsKept = AddLiterals(document.AddNumberStyle(name, format.DecimalPlaces, format.UsesGrouping), format);
                }
                if (HasUnsupportedNumberFormatProjection(style.IsDateLike, formatCode, format, timeOnly, literalsKept)) unsupported++;
                dataStyles.Add(style.StyleIndex, name);
            }
            targetStyle.DataStyleName = name;
        }
        if (HasUnsupportedExcelStyle(style) || HasUnsupportedBuiltInFormat(style)) unsupported++;
    }

    /// <summary>Adds the text style of a format that shows words around text, or null when the format shows the text alone.</summary>
    private static string? AddTextStyle(OdsDocument document, ExcelCellStyleInfo style, IDictionary<uint, string?> textStyles) {
        if (textStyles.TryGetValue(style.StyleIndex, out string? name)) return name;
        if (SpreadsheetNumberFormatDisplay.AddsTextLiterals(style.NumberFormatCode)) {
            var parts = new List<string?>();
            SpreadsheetNumberFormatDisplay.ComposeTextValue(string.Empty, style.NumberFormatCode,
                (part, isValue) => parts.Add(isValue ? null : part));
            name = "xlText" + style.StyleIndex.ToString(CultureInfo.InvariantCulture);
            document.AddTextStyle(name, parts);
        }
        textStyles.Add(style.StyleIndex, name);
        return name;
    }

    /// <summary>Carries the words a one-section number format shows before and after the number.</summary>
    private static bool AddLiterals(OdsDataStyle target, SpreadsheetNumberFormatSyntax format) {
        if (!format.IsValid || format.SectionCount > 1) return false;
        string before = string.Empty, after = string.Empty;
        bool inNumber = false;
        foreach (SpreadsheetNumberFormatToken token in format.Tokens) {
            if (token.Kind == SpreadsheetNumberFormatTokenKind.Literal) {
                string literal = token.Text[0] switch { '_' => " ", '*' => string.Empty, _ => token.Value };
                if (inNumber) after += literal; else before += literal;
            } else if (token.Kind is (SpreadsheetNumberFormatTokenKind.Placeholder or SpreadsheetNumberFormatTokenKind.DecimalSeparator
                or SpreadsheetNumberFormatTokenKind.GroupSeparator) && after.Length == 0) {
                inNumber = true;
            } else {
                return false;
            }
        }
        if (!inNumber) return false;
        if (before.Length > 0) target.Element.AddFirst(new XElement(OdfNamespaces.Number + "text", before));
        if (after.Length > 0) target.Element.Add(new XElement(OdfNamespaces.Number + "text", after));
        return true;
    }

    /// <summary>
    /// Finds the format of a style. Files leave out the codes of the formats that are built into Excel. Text and the short
    /// date of the system need none, because ODS cells without a format show both that way.
    /// </summary>
    private static string? GetNumberFormatCode(ExcelCellStyleInfo style) =>
        style.NumberFormatCode ?? (style.NumberFormatId is 14U or 49U || HasUnsupportedBuiltInFormat(style) ? null : ExcelBuiltInNumberFormats.GetCode(style.NumberFormatId));

    /// <summary>Whether a style has one of the built-in fraction and exponent formats. As plain numbers they would hide small values.</summary>
    private static bool HasUnsupportedBuiltInFormat(ExcelCellStyleInfo style) =>
        style.NumberFormatCode == null && style.NumberFormatId is (11U or 12U or 13U or 48U);

    /// <summary>Turns the date that stands for a time of day or a duration into that time, when its format shows no date.</summary>
    private static object? GetOdsValue(ExcelCellInfo cell, Dictionary<uint, (bool TimeOnly, bool Elapsed)> timeStyles) {
        if (cell.Value is not DateTime date || cell.Style == null) return cell.Value;
        if (!timeStyles.TryGetValue(cell.Style.StyleIndex, out (bool TimeOnly, bool Elapsed) shown)) {
            SpreadsheetNumberFormatSyntax format = SpreadsheetNumberFormatSyntax.Parse(GetNumberFormatCode(cell.Style) ?? "General");
            shown = (IsTimeOnly(format), HasElapsedUnit(format));
            timeStyles.Add(cell.Style.StyleIndex, shown);
        }
        return shown.TimeOnly && (shown.Elapsed || date.Year < 1900) ? date - ExcelDayZero : cell.Value;
    }

    private static readonly DateTime ExcelDayZero = new DateTime(1899, 12, 30);

    private static bool HasElapsedUnit(SpreadsheetNumberFormatSyntax format) =>
        format.Tokens.Any(static token => SpreadsheetNumberFormatDisplay.ElapsedUnit(token) != '\0');

    private static bool IsTimeOnly(SpreadsheetNumberFormatSyntax format) =>
        (HasElapsedUnit(format) || format.Tokens.Any(token => token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol &&
                (token.Value.IndexOf("h", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 token.Value.IndexOf("s", StringComparison.OrdinalIgnoreCase) >= 0))) &&
        !format.Tokens.Any(token => token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol &&
                (token.Value.IndexOf("y", StringComparison.OrdinalIgnoreCase) >= 0 ||
                 token.Value.IndexOf("d", StringComparison.OrdinalIgnoreCase) >= 0));

    private static bool HasUnsupportedNumberFormatProjection(
        bool isDateLike,
        string? formatCode,
        SpreadsheetNumberFormatSyntax format,
        bool timeOnly,
        bool literalsKept) {
        if (isDateLike) {
            if (literalsKept) return false;
            string projected = timeOnly ? "hh:mm:ss" : "yyyy-mm-dd";
            return !format.IsValid || format.SectionCount > 1 ||
                !string.Equals(formatCode, projected, StringComparison.OrdinalIgnoreCase);
        }
        return !format.IsValid || format.SectionCount > 1 || HasUnsupportedPlaceholderSemantics(format) ||
            format.Tokens.Any(token =>
                token.LocaleCode != null ||
                token.Kind == SpreadsheetNumberFormatTokenKind.BracketedDirective ||
                token.Kind == SpreadsheetNumberFormatTokenKind.ScalingSeparator ||
                token.Kind == SpreadsheetNumberFormatTokenKind.TextPlaceholder ||
                token.Kind == SpreadsheetNumberFormatTokenKind.Literal && !literalsKept ||
                token.Kind == SpreadsheetNumberFormatTokenKind.Other);
    }

    private static bool HasUnsupportedPlaceholderSemantics(SpreadsheetNumberFormatSyntax format) {
        bool afterDecimal = false;
        bool hasPlaceholder = false;
        int mandatoryIntegerDigits = 0;
        foreach (SpreadsheetNumberFormatToken token in format.Tokens) {
            if (token.Kind == SpreadsheetNumberFormatTokenKind.SectionSeparator) break;
            if (token.Kind == SpreadsheetNumberFormatTokenKind.DecimalSeparator) {
                afterDecimal = true;
                continue;
            }
            if (token.Kind != SpreadsheetNumberFormatTokenKind.Placeholder) continue;
            hasPlaceholder = true;
            if (token.Text.IndexOf('?') >= 0) return true;
            if (afterDecimal && token.Text.IndexOf('#') >= 0) return true;
            if (!afterDecimal) mandatoryIntegerDigits += token.Text.Count(character => character == '0');
        }
        return hasPlaceholder && mandatoryIntegerDigits != 1;
    }

    private static bool HasUnsupportedExcelStyle(ExcelCellStyleInfo style) {
        bool nonSolidPattern = !string.IsNullOrWhiteSpace(style.FillPatternToken) &&
            !string.Equals(style.FillPatternToken, "none", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(style.FillPatternToken, "solid", StringComparison.OrdinalIgnoreCase);
        return style.Border != null ||
            nonSolidPattern || style.FillGradientUnsupported || style.FillGradientStops.Count > 0 ||
            style.TextRotation.HasValue ||
            (style.HorizontalAlignment != null && ToOdfHorizontalAlignment(style.HorizontalAlignmentToken) == null) ||
            (style.VerticalAlignment != null && ToOdfVerticalAlignment(style.VerticalAlignmentToken) == null) ||
            (style.Indent.HasValue && style.Indent.Value > 0U) || style.ShrinkToFit;
    }

    private static string? ToOdfHorizontalAlignment(string? value) => value switch {
        "left" => "left",
        "center" => "center",
        "right" => "right",
        "justify" => "justify",
        _ => null
    };

    private static string? ToOdfVerticalAlignment(string? value) => value switch {
        "top" => "top",
        "center" => "middle",
        "bottom" => "bottom",
        _ => null
    };

    private static int ApplyOdsStyle(
        ExcelCell target,
        OdsCellRun style,
        IReadOnlyDictionary<string, OdsDataStyle> dataStyles,
        IReadOnlyDictionary<string, string> textFormats,
        Dictionary<(uint BaseStyle, ExcelHorizontalAlignment? Horizontal,
            ExcelVerticalAlignment? Vertical, bool? Wrap), uint> layoutStyleIndexes,
        out bool unsupportedDataStyleFormat,
        ref int approximatedDataStyleFormats,
        ref int approximatedFontFamilyLists,
        ref int unsupportedFontFamilies,
        ref int approximatedTextDecorations,
        ref int unsupportedCapitalization,
        ref int unsupportedCellLayout,
        CultureInfo textCaseCulture) {
        int unsupported = 0;
        unsupportedDataStyleFormat = false;
        if (style.Bold.HasValue) target.Bold(style.Bold.Value);
        if (style.Italic.HasValue) target.Italic(style.Italic.Value);
        OfficeTextDecorationStyle? underline = MapOdfUnderline(
            style.Underline,
            style.NativeUnderlineStyle,
            style.NativeUnderlineType,
            out bool approximatedUnderline);
        if (underline.HasValue) target.UnderlineStyle(underline.Value);
        if (approximatedUnderline) approximatedTextDecorations++;
        bool hasStrike = style.Strikethrough == true &&
            style.NativeLineThroughStyle != OdfTextDecorationStyle.None &&
            style.NativeLineThroughType != OdfTextDecorationType.None;
        if (hasStrike) target.Strikethrough();
        if (hasStrike && (style.NativeLineThroughStyle is not null and not OdfTextDecorationStyle.Solid ||
                          style.NativeLineThroughType == OdfTextDecorationType.Double)) approximatedTextDecorations++;
        if (style.Baseline.HasValue) {
            target.Baseline(style.Baseline.Value switch {
                OfficeTextBaseline.Superscript => OfficeTextBaseline.Superscript,
                OfficeTextBaseline.Subscript => OfficeTextBaseline.Subscript,
                _ => OfficeTextBaseline.Normal
            });
        }
        bool hasTextTransform = style.TextCase is OfficeTextCase.Uppercase
            or OfficeTextCase.Lowercase
            or OfficeTextCase.Capitalize;
        if (hasTextTransform && target.GetValue().HasFormula) {
            unsupportedCapitalization++;
        } else if (style.TextCase == OfficeTextCase.Uppercase) {
            target.TransformTextCase(OfficeTextCase.Uppercase, textCaseCulture);
        } else if (style.TextCase == OfficeTextCase.Lowercase) {
            target.TransformTextCase(OfficeTextCase.Lowercase, textCaseCulture);
        } else if (style.TextCase == OfficeTextCase.Capitalize) {
            target.TransformTextCase(OfficeTextCase.Capitalize, textCaseCulture);
        }
        if (style.SmallCaps == true) unsupportedCapitalization++;
        if (style.FontSizeValue.HasValue) {
            if (style.FontSizeValue.Value.TryToPoints(out double points)) target.FontSize(global::OfficeIMO.OfficeLength.Points(points));
            else unsupported++;
        }
        string? fontFamily = SelectOdfFontFamily(style.FontFamily,
            ref approximatedFontFamilyLists, ref unsupportedFontFamilies);
        if (fontFamily != null) target.FontFamily(fontFamily);
        if (style.Color.HasValue) target.Color(OfficeColor.Parse(style.Color.Value.ToString()));
        if (style.BackgroundColor.HasValue) target.FillColor(OfficeColor.Parse(style.BackgroundColor.Value.ToString()));
        string? textAlign = style.AlignmentToken;
        string? textAlignSource = style.TextAlignSource;
        ExcelHorizontalAlignment? horizontal = null;
        if (textAlignSource == "fix" && textAlign == null ||
            textAlign != null && textAlignSource is not (null or "fix") ||
            textAlignSource != null && textAlignSource != "fix" && textAlignSource != "value-type") {
            unsupportedCellLayout++;
        } else {
            switch (textAlign) {
                case "left" or "start": horizontal = ExcelHorizontalAlignment.Left; break;
                case "center": horizontal = ExcelHorizontalAlignment.Center; break;
                case "right" or "end": horizontal = ExcelHorizontalAlignment.Right; break;
                case "justify": horizontal = ExcelHorizontalAlignment.Justify; break;
                case not null: unsupportedCellLayout++; break;
            }
        }
        ExcelVerticalAlignment? vertical = null;
        switch (style.VerticalAlignmentToken) {
            case "top": vertical = ExcelVerticalAlignment.Top; break;
            case "middle": vertical = ExcelVerticalAlignment.Center; break;
            case "bottom": vertical = ExcelVerticalAlignment.Bottom; break;
            case not null: unsupportedCellLayout++; break;
        }
        bool? wrap = null;
        switch (style.WrapOption) {
            case "wrap": wrap = true; break;
            case "no-wrap": wrap = false; break;
            case not null: unsupportedCellLayout++; break;
        }
        target.Sheet.CellLayout(target.Row, target.Column, horizontal, vertical, wrap, layoutStyleIndexes);
        if (style.NumberFormatName != null && dataStyles.TryGetValue(style.NumberFormatName, out OdsDataStyle? dataStyle)) {
            if (dataStyle.TryGetExcelNumberFormatCode(dataStyle.ShowsNamesOfCellLanguage ? style.LanguageTag : null, out string formatCode, out bool approximated)) {
                target.NumberFormat(formatCode);
                if (approximated) approximatedDataStyleFormats++;
            } else {
                unsupportedDataStyleFormat = true;
            }
        } else if (style.NumberFormatName != null && textFormats.TryGetValue(style.NumberFormatName, out string? textFormat)) {
            if (textFormat.Length > 0) target.NumberFormat(textFormat);
            else unsupportedDataStyleFormat = true;
        }
        return unsupported;
    }

    private static OfficeTextDecorationStyle? MapOdfUnderline(
        bool? enabled,
        OdfTextDecorationStyle? style,
        OdfTextDecorationType? type,
        out bool approximated) {
        approximated = false;
        if (enabled != true || style == OdfTextDecorationStyle.None || type == OdfTextDecorationType.None) return null;
        if (style is not null and not OdfTextDecorationStyle.Solid) approximated = true;
        return type == OdfTextDecorationType.Double ? OfficeTextDecorationStyle.Double : OfficeTextDecorationStyle.Single;
    }

    private static string? SelectOdfFontFamily(string? value,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (!OdfFontFamilySyntax.TryParse(value, out OdfFontFamilySyntax? syntax)) {
            unsupportedFontFamilies++;
            return null;
        }
        if (syntax!.HasFallbacks) approximatedFontFamilyLists++;
        return syntax.PrimaryFamily;
    }

    private static bool IsNumeric(object value) {
        TypeCode code = Type.GetTypeCode(value.GetType());
        return code >= TypeCode.SByte && code <= TypeCode.Decimal;
    }

    private static bool HasRichTextFormatting(ExcelRichTextRun run) =>
        run.Bold || run.Italic || run.Underline || run.Strikethrough ||
        (run.UnderlineStyle.HasValue && run.UnderlineStyle.Value != OfficeTextDecorationStyle.None) ||
        run.Color.HasValue || !string.IsNullOrWhiteSpace(run.FontFamily) ||
        run.FontSize.HasValue || run.Baseline.HasValue || run.Outline || run.Shadow ||
        run.Condense || run.Extend || run.FontFamilyClassification.HasValue || run.FontCharacterSet.HasValue;
}
