using System.Collections;
using System.Globalization;
using System.Management.Automation;
using OfficeIMO.Pdf;

namespace PSWriteOffice.Services.Pdf;

internal sealed class PdfTableStyleOptions
{
    internal string? TableStyle { get; set; }
    internal string? HeaderFill { get; set; }
    internal string? HeaderTextColor { get; set; }
    internal string? TextColor { get; set; }
    internal string? RowStripeFill { get; set; }
    internal string? BorderColor { get; set; }
    internal double? BorderWidth { get; set; }
    internal double? FontSize { get; set; }
    internal double? HeaderFontSize { get; set; }
    internal double? LineHeight { get; set; }
    internal double? CellPaddingX { get; set; }
    internal double? CellPaddingY { get; set; }
    internal double? CellPaddingLeft { get; set; }
    internal double? CellPaddingRight { get; set; }
    internal double? CellPaddingTop { get; set; }
    internal double? CellPaddingBottom { get; set; }
    internal double? SpacingBefore { get; set; }
    internal double? SpacingAfter { get; set; }
    internal string? Caption { get; set; }
    internal OfficeAlignment? CaptionAlign { get; set; }
    internal string? CaptionColor { get; set; }
    internal double? CaptionFontSize { get; set; }
    internal double? CaptionSpacingAfter { get; set; }
    internal double? MaxWidth { get; set; }
    internal double? LeftIndent { get; set; }
    internal double? MinimumShrinkFontSize { get; set; }
    internal double[]? ColumnWidthPoints { get; set; }
    internal double[]? ColumnMinWidthPoints { get; set; }
    internal double[]? ColumnMaxWidthPoints { get; set; }
    internal double[]? ColumnWidthWeights { get; set; }
    internal OfficeAlignment[]? ColumnAlign { get; set; }
    internal bool? AutoFitColumns { get; set; }
    internal bool? RightAlignNumeric { get; set; }
    internal bool? ShrinkTextToFit { get; set; }
    internal bool? KeepTogether { get; set; }
    internal bool? KeepWithNext { get; set; }
    internal bool? NoBorder { get; set; }
    internal bool? NoHeaderFill { get; set; }
    internal bool? NoRowStripeFill { get; set; }
    internal int? HeaderRowCount { get; set; }
    internal int? RepeatHeaderRowCount { get; set; }
    internal int? FooterRowCount { get; set; }
    internal bool? RepeatFooterRows { get; set; }
    internal PdfTablePageSummary? PageSummary { get; set; }

    internal bool HasAnyValue =>
        !string.IsNullOrWhiteSpace(TableStyle) ||
        !string.IsNullOrWhiteSpace(HeaderFill) ||
        !string.IsNullOrWhiteSpace(HeaderTextColor) ||
        !string.IsNullOrWhiteSpace(TextColor) ||
        !string.IsNullOrWhiteSpace(RowStripeFill) ||
        !string.IsNullOrWhiteSpace(BorderColor) ||
        BorderWidth.HasValue ||
        FontSize.HasValue ||
        HeaderFontSize.HasValue ||
        LineHeight.HasValue ||
        CellPaddingX.HasValue ||
        CellPaddingY.HasValue ||
        CellPaddingLeft.HasValue ||
        CellPaddingRight.HasValue ||
        CellPaddingTop.HasValue ||
        CellPaddingBottom.HasValue ||
        SpacingBefore.HasValue ||
        SpacingAfter.HasValue ||
        !string.IsNullOrWhiteSpace(Caption) ||
        CaptionAlign.HasValue ||
        !string.IsNullOrWhiteSpace(CaptionColor) ||
        CaptionFontSize.HasValue ||
        CaptionSpacingAfter.HasValue ||
        MaxWidth.HasValue ||
        LeftIndent.HasValue ||
        MinimumShrinkFontSize.HasValue ||
        HasValues(ColumnWidthPoints) ||
        HasValues(ColumnMinWidthPoints) ||
        HasValues(ColumnMaxWidthPoints) ||
        HasValues(ColumnWidthWeights) ||
        HasValues(ColumnAlign) ||
        AutoFitColumns.HasValue ||
        RightAlignNumeric.HasValue ||
        ShrinkTextToFit.HasValue ||
        KeepTogether.HasValue ||
        KeepWithNext.HasValue ||
        NoBorder.HasValue ||
        NoHeaderFill.HasValue ||
        NoRowStripeFill.HasValue ||
        HeaderRowCount.HasValue ||
        RepeatHeaderRowCount.HasValue ||
        FooterRowCount.HasValue ||
        RepeatFooterRows.HasValue ||
        PageSummary != null;

    private static bool HasValues<T>(T[]? value) => value != null && value.Length > 0;
}

internal static class PdfTableStyleBuilder
{
    internal static PdfTableStyle? Create(PdfTableStyleOptions options)
    {
        if (!options.HasAnyValue)
        {
            return null;
        }

        var style = ResolvePreset(options.TableStyle);

        if (options.HeaderFill != null) style.HeaderFill = PdfCommandUtilities.ParseColor(options.HeaderFill);
        if (options.HeaderTextColor != null) style.HeaderTextColor = PdfCommandUtilities.ParseColor(options.HeaderTextColor);
        if (options.TextColor != null) style.TextColor = PdfCommandUtilities.ParseColor(options.TextColor);
        if (options.RowStripeFill != null) style.BandedRowFill = PdfCommandUtilities.ParseColor(options.RowStripeFill);
        if (options.BorderColor != null) style.BorderColor = PdfCommandUtilities.ParseColor(options.BorderColor);
        if (options.BorderWidth.HasValue) style.BorderWidth = global::OfficeIMO.OfficeLength.Points(options.BorderWidth.Value);
        if (options.FontSize.HasValue) style.FontSize = global::OfficeIMO.OfficeLength.Points(options.FontSize.Value);
        if (options.HeaderFontSize.HasValue) style.HeaderFontSize = global::OfficeIMO.OfficeLength.Points(options.HeaderFontSize.Value);
        if (options.LineHeight.HasValue) style.LineHeight = options.LineHeight.Value;
        if (options.CellPaddingX.HasValue) { style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(options.CellPaddingX.Value); style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(options.CellPaddingX.Value); }
        if (options.CellPaddingY.HasValue) { style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(options.CellPaddingY.Value); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(options.CellPaddingY.Value); }
        if (options.CellPaddingLeft.HasValue) style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(options.CellPaddingLeft.Value);
        if (options.CellPaddingRight.HasValue) style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(options.CellPaddingRight.Value);
        if (options.CellPaddingTop.HasValue) style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(options.CellPaddingTop.Value);
        if (options.CellPaddingBottom.HasValue) style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(options.CellPaddingBottom.Value);
        if (options.SpacingBefore.HasValue) style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(options.SpacingBefore.Value);
        if (options.SpacingAfter.HasValue) style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(options.SpacingAfter.Value);
        if (options.Caption != null) style.Caption = options.Caption;
        if (options.CaptionAlign.HasValue) style.CaptionAlignment = options.CaptionAlign.Value;
        if (options.CaptionColor != null) style.CaptionColor = PdfCommandUtilities.ParseColor(options.CaptionColor);
        if (options.CaptionFontSize.HasValue) style.CaptionFontSize = global::OfficeIMO.OfficeLength.Points(options.CaptionFontSize.Value);
        if (options.CaptionSpacingAfter.HasValue) style.CaptionSpacingAfter = global::OfficeIMO.OfficeLength.Points(options.CaptionSpacingAfter.Value);
        if (options.MaxWidth.HasValue) style.MaxWidth = global::OfficeIMO.OfficeLength.Points(options.MaxWidth.Value);
        if (options.LeftIndent.HasValue) style.IndentStart = global::OfficeIMO.OfficeLength.Points(options.LeftIndent.Value);
        if (options.MinimumShrinkFontSize.HasValue) style.MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(options.MinimumShrinkFontSize.Value);
        if (options.ColumnWidthPoints is { Length: > 0 }) style.ColumnWidths = options.ColumnWidthPoints.Select(value => (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(value)).ToList();
        if (options.ColumnMinWidthPoints is { Length: > 0 }) style.ColumnMinWidths = options.ColumnMinWidthPoints.Select(value => (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(value)).ToList();
        if (options.ColumnMaxWidthPoints is { Length: > 0 }) style.ColumnMaxWidths = options.ColumnMaxWidthPoints.Select(value => (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(value)).ToList();
        if (options.ColumnWidthWeights is { Length: > 0 }) style.ColumnWidthWeights = options.ColumnWidthWeights.ToList();
        if (options.ColumnAlign is { Length: > 0 }) style.Alignments = options.ColumnAlign.ToList();
        if (options.AutoFitColumns.HasValue) style.AutoFitColumns = options.AutoFitColumns.Value;
        if (options.RightAlignNumeric.HasValue) style.RightAlignNumeric = options.RightAlignNumeric.Value;
        if (options.ShrinkTextToFit.HasValue) style.ShrinkTextToFit = options.ShrinkTextToFit.Value;
        if (options.KeepTogether.HasValue) style.KeepTogether = options.KeepTogether.Value;
        if (options.KeepWithNext.HasValue) style.KeepWithNext = options.KeepWithNext.Value;
        if (options.NoBorder == true)
        {
            style.BorderColor = null;
            style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0);
        }

        if (options.NoHeaderFill == true) style.HeaderFill = null;
        if (options.NoRowStripeFill == true) style.BandedRowFill = null;
        if (options.HeaderRowCount.HasValue) style.HeaderRowCount = options.HeaderRowCount.Value;
        if (options.RepeatHeaderRowCount.HasValue) style.RepeatHeaderRowCount = options.RepeatHeaderRowCount.Value;
        if (options.FooterRowCount.HasValue) style.FooterRowCount = options.FooterRowCount.Value;
        if (options.RepeatFooterRows.HasValue) style.RepeatFooterRows = options.RepeatFooterRows.Value;
        if (options.PageSummary != null) style.PageSummary = options.PageSummary;

        return style;
    }

    internal static PdfTableStyle? CreateFromSpecification(object specification)
    {
        return Create(new PdfTableStyleOptions
        {
            TableStyle = GetString(specification, "TableStyle", "Style", "WordTableStyle"),
            HeaderFill = GetString(specification, "HeaderFill"),
            HeaderTextColor = GetString(specification, "HeaderTextColor"),
            TextColor = GetString(specification, "TextColor"),
            RowStripeFill = GetString(specification, "RowStripeFill"),
            BorderColor = GetString(specification, "BorderColor"),
            BorderWidth = GetDouble(specification, "BorderWidth"),
            FontSize = GetDouble(specification, "FontSize"),
            HeaderFontSize = GetDouble(specification, "HeaderFontSize"),
            LineHeight = GetDouble(specification, "LineHeight"),
            CellPaddingX = GetDouble(specification, "CellPaddingX", "PaddingX"),
            CellPaddingY = GetDouble(specification, "CellPaddingY", "PaddingY"),
            SpacingBefore = GetDouble(specification, "SpacingBefore"),
            SpacingAfter = GetDouble(specification, "SpacingAfter"),
            Caption = GetString(specification, "Caption"),
            CaptionAlign = GetEnum<OfficeAlignment>(specification, "CaptionAlign"),
            CaptionColor = GetString(specification, "CaptionColor"),
            CaptionFontSize = GetDouble(specification, "CaptionFontSize"),
            MinimumShrinkFontSize = GetDouble(specification, "MinimumShrinkFontSize", "MinShrinkFontSize"),
            ColumnWidthPoints = GetDoubleArray(specification, "ColumnWidthPoints", "ColumnWidths"),
            ColumnWidthWeights = GetDoubleArray(specification, "ColumnWidthWeights", "ColumnWeights"),
            ColumnAlign = GetEnumArray<OfficeAlignment>(specification, "ColumnAlign", "ColumnAlignment"),
            AutoFitColumns = GetBool(specification, "AutoFitColumns"),
            RightAlignNumeric = GetBool(specification, "RightAlignNumeric"),
            ShrinkTextToFit = GetBool(specification, "ShrinkTextToFit", "FitTextToCell"),
            KeepTogether = GetBool(specification, "KeepTogether"),
            KeepWithNext = GetBool(specification, "KeepWithNext"),
            NoBorder = GetBool(specification, "NoBorder"),
            NoHeaderFill = GetBool(specification, "NoHeaderFill"),
            NoRowStripeFill = GetBool(specification, "NoRowStripeFill"),
            HeaderRowCount = GetInt(specification, "HeaderRowCount"),
            RepeatHeaderRowCount = GetInt(specification, "RepeatHeaderRowCount"),
            FooterRowCount = GetInt(specification, "FooterRowCount")
        });
    }

    private static PdfTableStyle ResolvePreset(string? styleName)
    {
        if (string.IsNullOrWhiteSpace(styleName))
        {
            return new PdfTableStyle();
        }

        return Normalize(styleName!) switch
        {
            "light" => PdfTableStyles.Light(),
            "minimal" => PdfTableStyles.Minimal(),
            "rightalignednumbers" => PdfTableStyles.RightAlignedNumbers(),
            "technicaldocument" or "technical" => PdfTableStyles.TechnicalDocument(),
            "compact" => PdfTableStyles.Compact(),
            "report" => PdfTableStyles.Report(),
            _ => PdfTableStyles.FromWordTableStyle(styleName!)
        };
    }

    private static string? GetString(object specification, params string[] names)
    {
        var value = GetValue(specification, names);
        return value == null ? null : Convert.ToString(value, CultureInfo.InvariantCulture);
    }

    private static double? GetDouble(object specification, params string[] names)
    {
        var value = GetValue(specification, names);
        return value == null ? null : Convert.ToDouble(value, CultureInfo.InvariantCulture);
    }

    private static int? GetInt(object specification, params string[] names)
    {
        var value = GetValue(specification, names);
        return value == null ? null : Convert.ToInt32(value, CultureInfo.InvariantCulture);
    }

    private static bool GetBool(object specification, params string[] names)
    {
        var value = GetValue(specification, names);
        return value != null && Convert.ToBoolean(value, CultureInfo.InvariantCulture);
    }

    private static TEnum? GetEnum<TEnum>(object specification, params string[] names)
        where TEnum : struct
    {
        var value = GetValue(specification, names);
        if (value == null)
        {
            return null;
        }

        return value is TEnum typed
            ? typed
            : (TEnum)Enum.Parse(typeof(TEnum), Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty, ignoreCase: true);
    }

    private static double[]? GetDoubleArray(object specification, params string[] names)
    {
        var value = GetValue(specification, names);
        if (value == null)
        {
            return null;
        }

        if (value is string)
        {
            return new[] { Convert.ToDouble(value, CultureInfo.InvariantCulture) };
        }

        if (value is IEnumerable enumerable)
        {
            return enumerable.Cast<object?>()
                .Where(item => item != null)
                .Select(item => Convert.ToDouble(item, CultureInfo.InvariantCulture))
                .ToArray();
        }

        return new[] { Convert.ToDouble(value, CultureInfo.InvariantCulture) };
    }

    private static TEnum[]? GetEnumArray<TEnum>(object specification, params string[] names)
        where TEnum : struct
    {
        var value = GetValue(specification, names);
        if (value == null)
        {
            return null;
        }

        if (value is string || value is TEnum)
        {
            return new[] { ConvertEnum<TEnum>(value) };
        }

        if (value is IEnumerable enumerable)
        {
            return enumerable.Cast<object?>()
                .Where(item => item != null)
                .Select(item => ConvertEnum<TEnum>(item!))
                .ToArray();
        }

        return new[] { ConvertEnum<TEnum>(value) };
    }

    private static TEnum ConvertEnum<TEnum>(object value)
        where TEnum : struct
    {
        return value is TEnum typed
            ? typed
            : (TEnum)Enum.Parse(typeof(TEnum), Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty, ignoreCase: true);
    }

    private static object? GetValue(object specification, params string[] names)
    {
        if (specification is IDictionary dictionary)
        {
            foreach (DictionaryEntry entry in dictionary)
            {
                var key = Convert.ToString(entry.Key, CultureInfo.InvariantCulture);
                if (names.Any(name => string.Equals(name, key, StringComparison.OrdinalIgnoreCase)))
                {
                    return entry.Value;
                }
            }
        }

        var psObject = PSObject.AsPSObject(specification);
        foreach (var name in names)
        {
            var property = psObject.Properties
                .Cast<PSPropertyInfo>()
                .FirstOrDefault(candidate => string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase));
            if (property != null)
            {
                return property.Value;
            }
        }

        return null;
    }

    private static string Normalize(string value)
    {
        return value.Replace("-", string.Empty).Replace("_", string.Empty).Replace(" ", string.Empty).ToLowerInvariant();
    }
}
