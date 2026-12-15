namespace OfficeIMO.Html;

internal sealed class HtmlStyleDeclaration {
    internal static readonly HtmlStyleDeclaration Empty = new HtmlStyleDeclaration();

    internal bool? Bold { get; set; }

    internal bool? Italic { get; set; }

    internal bool? Underline { get; set; }

    internal OfficeTextDecorationStyle? UnderlineStyle { get; set; }

    internal RtfColor? UnderlineColor { get; set; }

    internal bool? Strikethrough { get; set; }

    internal bool? DoubleStrikethrough { get; set; }

    internal bool? Hidden { get; set; }

    internal bool? Outline { get; set; }

    internal bool? Shadow { get; set; }

    internal bool? Emboss { get; set; }

    internal bool? Imprint { get; set; }

    internal RtfCapsStyle? CapsStyle { get; set; }

    internal RtfVerticalPosition? VerticalPosition { get; set; }

    internal RtfTextDirection? Direction { get; set; }

    internal int? LanguageId { get; set; }

    internal OfficeAlignment? TextAlignment { get; set; }

    // start or end: TextAlignment holds the left-to-right side and flips for right-to-left text.
    internal bool TextAlignmentIsLogical { get; set; }

    internal RtfColor? ForegroundColor { get; set; }

    internal RtfColor? BackgroundColor { get; set; }

    internal RtfColor? ShadingForegroundColor { get; set; }

    internal int? ShadingPatternValue { get; set; }

    internal int? ShadingPatternPercent { get; set; }

    internal RtfShadingPattern? ShadingPattern { get; set; }

    internal string? FontFamily { get; set; }

    internal double? FontSizePoints { get; set; }

    internal int? CharacterSpacingTwips { get; set; }

    internal int? CharacterScalePercent { get; set; }

    internal int? CharacterOffsetHalfPoints { get; set; }

    internal int? LeftIndentTwips { get; set; }

    internal int? RightIndentTwips { get; set; }

    internal int? FirstLineIndentTwips { get; set; }

    internal int? SpaceBeforeTwips { get; set; }

    internal int? SpaceAfterTwips { get; set; }

    internal int? LineSpacingTwips { get; set; }

    internal bool? LineSpacingMultiple { get; set; }

    internal bool PageBreakBefore { get; set; }

    internal bool PageBreakAfter { get; set; }

    internal OfficeTextVerticalAlignment? TableCellVerticalAlignment { get; set; }

    internal RtfTableCellTextFlow? TableCellTextFlow { get; set; }

    internal int? TableWidth { get; set; }

    internal RtfTableWidthUnit? TableWidthUnit { get; set; }

    internal int? TableHeightTwips { get; set; }

    internal int? PaddingTopTwips { get; set; }

    internal int? PaddingLeftTwips { get; set; }

    internal int? PaddingBottomTwips { get; set; }

    internal int? PaddingRightTwips { get; set; }

    internal HtmlBorderDeclaration? TopBorder { get; set; }

    internal HtmlBorderDeclaration? LeftBorder { get; set; }

    internal HtmlBorderDeclaration? BottomBorder { get; set; }

    internal HtmlBorderDeclaration? RightBorder { get; set; }

    internal bool? HideCellMark { get; set; }

    internal bool? NoWrap { get; set; }

    internal bool? FitText { get; set; }

    internal bool HasBorderFormatting =>
        TopBorder != null ||
        LeftBorder != null ||
        BottomBorder != null ||
        RightBorder != null;

    internal bool HasInlineFormatting =>
        Bold.HasValue ||
        Italic.HasValue ||
        Underline.HasValue ||
        UnderlineStyle.HasValue ||
        UnderlineColor != null ||
        Strikethrough.HasValue ||
        DoubleStrikethrough.HasValue ||
        Hidden.HasValue ||
        Outline.HasValue ||
        Shadow.HasValue ||
        Emboss.HasValue ||
        Imprint.HasValue ||
        CapsStyle.HasValue ||
        VerticalPosition.HasValue ||
        Direction.HasValue ||
        LanguageId.HasValue ||
        ForegroundColor != null ||
        BackgroundColor != null ||
        ShadingForegroundColor != null ||
        ShadingPatternPercent.HasValue ||
        ShadingPattern.HasValue ||
        FontFamily != null ||
        FontSizePoints.HasValue ||
        CharacterSpacingTwips.HasValue ||
        CharacterScalePercent.HasValue ||
        CharacterOffsetHalfPoints.HasValue ||
        HasBorderFormatting;
}
