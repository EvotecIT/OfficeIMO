namespace OfficeIMO.Rtf.Writing;

internal sealed partial class RtfWriteContext {
    private sealed class MaterializationCounts {
        internal int Paragraphs;
        internal int Runs;
    }

    internal void TrackMaterialization(RtfConversionReport? report) {
        if (FormattingDocument != null && report != null) Counts = new MaterializationCounts();
    }

    internal void ReportMaterialization(RtfConversionReport? report) {
        if (Counts == null || Counts.Paragraphs + Counts.Runs == 0 || report == null) return;
        report.Add(OfficeDiagnosticSeverity.Information, "RtfNormalizationFormattingInheritanceMaterialized",
            "Formatting that comes from styles is also written in the text, for readers without style support. The styles, their use and the appearance are kept.",
            RtfConversionAction.Preserved, sourcePath: "Document", feature: "FormattingInheritance",
            count: Counts.Paragraphs + Counts.Runs,
            detail: "Paragraphs=" + Counts.Paragraphs.ToString(CultureInfo.InvariantCulture) + ";Runs=" + Counts.Runs.ToString(CultureInfo.InvariantCulture));
    }

    private static bool HasMaterializedRunFormatting(RtfRun source, RtfRun resolved) =>
        source.DirectBold != resolved.DirectBold || source.DirectItalic != resolved.DirectItalic ||
        source.DirectHidden != resolved.DirectHidden || source.DirectUnderlineStyle != resolved.DirectUnderlineStyle ||
        source.FontSize != resolved.FontSize || source.FontId != resolved.FontId ||
        source.ForegroundColorIndex != resolved.ForegroundColorIndex || source.HighlightColorIndex != resolved.HighlightColorIndex;

    private bool HasMaterializedParagraphFormatting(RtfParagraph source, RtfParagraph resolved) =>
        source.ListId != resolved.ListId || source.ListLevel != resolved.ListLevel ||
        source.DirectAlignment != resolved.DirectAlignment || source.Direction != resolved.Direction ||
        source.DirectPageBreakBefore != resolved.DirectPageBreakBefore || source.DirectKeepWithNext != resolved.DirectKeepWithNext ||
        source.DirectKeepLinesTogether != resolved.DirectKeepLinesTogether || source.DirectSuppressLineNumbers != resolved.DirectSuppressLineNumbers ||
        source.LeftIndentTwips != resolved.LeftIndentTwips || source.RightIndentTwips != resolved.RightIndentTwips ||
        source.FirstLineIndentTwips != resolved.FirstLineIndentTwips || HasMaterializedParagraphSpacing(source, resolved, before: true) ||
        HasMaterializedParagraphSpacing(source, resolved, before: false) || source.SpacingBeforeAuto != resolved.SpacingBeforeAuto ||
        source.SpacingAfterAuto != resolved.SpacingAfterAuto ||
        (!source.UseParsedParagraphDefaults && (source.LineSpacingTwips != resolved.LineSpacingTwips ||
            source.LineSpacingMultiple != resolved.LineSpacingMultiple)) || source.BackgroundColorIndex != resolved.BackgroundColorIndex ||
        source.ShadingForegroundColorIndex != resolved.ShadingForegroundColorIndex || source.ShadingPatternPercent != resolved.ShadingPatternPercent ||
        source.ShadingPattern != resolved.ShadingPattern || source.AutoHyphenation != resolved.AutoHyphenation ||
        source.ContextualSpacing != resolved.ContextualSpacing || source.AdjustRightIndent != resolved.AdjustRightIndent ||
        source.SnapToLineGrid != resolved.SnapToLineGrid || source.WidowControl != resolved.WidowControl || source.OutlineLevel != resolved.OutlineLevel ||
        (source.TabStops.Count == 0 && resolved.TabStops.Count > 0) ||
        InheritsBorder(source.TopBorder, resolved.TopBorder) || InheritsBorder(source.LeftBorder, resolved.LeftBorder) ||
        InheritsBorder(source.BottomBorder, resolved.BottomBorder) || InheritsBorder(source.RightBorder, resolved.RightBorder) ||
        InheritsBorder(source.BetweenBorder, resolved.BetweenBorder) ||
        (!source.Frame.HasAnyValue && resolved.Frame.HasAnyValue) || (!source.LegacyNumbering.HasAnyValue && resolved.LegacyNumbering.HasAnyValue);

    // A side that states only some of its settings takes the others from the style.
    private static bool InheritsBorder(RtfParagraphBorder source, RtfParagraphBorder resolved) =>
        source.DirectStyle != resolved.DirectStyle || source.Width != resolved.Width || source.Space != resolved.Space ||
        source.ColorIndex == null && source.Color == null && (resolved.ColorIndex != null || resolved.Color != null);

    private bool HasMaterializedParagraphSpacing(RtfParagraph source, RtfParagraph resolved, bool before) {
        int? original = before ? source.SpaceBeforeTwips : source.SpaceAfterTwips;
        int? effective = before ? resolved.SpaceBeforeTwips : resolved.SpaceAfterTwips;
        bool? automatic = before ? resolved.SpacingBeforeAuto : resolved.SpacingAfterAuto;
        if (original == effective) return false;
        // Writing an implicit parsed zero does not flatten style inheritance.
        // Preserve the diagnostic when an actual style supplied even that zero.
        return !source.UseParsedParagraphDefaults || original.HasValue || automatic == true || effective != 0 ||
            FormattingDocument!.HasParagraphStyleSpacing(source, before);
    }
}
