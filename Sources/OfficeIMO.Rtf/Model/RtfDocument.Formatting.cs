namespace OfficeIMO.Rtf;

/// <content>Resolves authored style references through the shared semantic model.</content>
public sealed partial class RtfDocument {
    /// <summary>Returns an independent paragraph copy with inherited paragraph formatting applied. Missing bases and cycles stop the style chain at the last reachable entry.</summary>
    public RtfParagraph ResolveParagraphFormatting(RtfParagraph paragraph) {
        ArgumentNullException.ThrowIfNull(paragraph);
        var result = new RtfCloneContext().Clone(paragraph)!;
        return ApplyParagraphListFormatting(ApplyParagraphInheritance(result));
    }

    internal RtfParagraph GetParagraphFormatting(RtfParagraph paragraph) => ApplyParagraphListFormatting(ApplyParagraphInheritance(BindFormattingView(paragraph.CopyFormattingView(), paragraph)));

    // Colours set through the public members get table indexes before inheritance compares indexes. Only the styles this
    // view inherits from matter, and a stylesheet can be long, so the others are left for the whole-document binding.
    private T BindFormattingView<T>(T view, RtfParagraph paragraph, RtfRun? run = null) where T : IRtfColorElement {
        foreach (IRtfColorElement style in GetFormattingStyleChain(paragraph.StyleId ?? 0, RtfStyleKind.Paragraph)) style.BindColors(this);
        if (run != null) foreach (IRtfColorElement style in GetFormattingStyleChain(run.StyleId, RtfStyleKind.Character)) style.BindColors(this);
        view.BindColors(this);
        return view;
    }

    private RtfParagraph ApplyParagraphInheritance(RtfParagraph result) {
        foreach (RtfStyle style in GetFormattingStyleChain(result.StyleId ?? 0, RtfStyleKind.Paragraph).Reverse()) {
            result.ListId ??= style.ListId;
            result.ListLevel ??= style.ListLevel;
            result.DirectAlignment ??= style.Alignment;
            result.DirectPageBreakBefore ??= style.PageBreakBefore;
            result.DirectKeepWithNext ??= style.KeepWithNext;
            result.DirectKeepLinesTogether ??= style.KeepLinesTogether;
            result.DirectSuppressLineNumbers ??= style.SuppressLineNumbers;
            result.Direction ??= style.ParagraphDirection;
            result.LeftIndentTwips ??= style.LeftIndentTwips;
            result.RightIndentTwips ??= style.RightIndentTwips;
            result.FirstLineIndentTwips ??= style.FirstLineIndentTwips;
            result.SpaceBeforeTwips ??= style.SpaceBeforeTwips;
            result.SpaceAfterTwips ??= style.SpaceAfterTwips;
            result.SpacingBeforeAuto ??= style.SpacingBeforeAuto;
            result.SpacingAfterAuto ??= style.SpacingAfterAuto;
            if (!result.UseParsedParagraphDefaults) {
                result.LineSpacingTwips ??= style.LineSpacingTwips;
                result.LineSpacingMultiple ??= style.LineSpacingMultiple;
            }
            result.BackgroundColorIndex ??= style.BackgroundColorIndex;
            result.ShadingForegroundColorIndex ??= style.ShadingForegroundColorIndex;
            result.ShadingPatternPercent ??= style.ShadingPatternPercent;
            result.AutoHyphenation ??= style.AutoHyphenation;
            result.ContextualSpacing ??= style.ContextualSpacing;
            result.AdjustRightIndent ??= style.AdjustRightIndent;
            result.SnapToLineGrid ??= style.SnapToLineGrid;
            result.WidowControl ??= style.WidowControl;
            result.OutlineLevel ??= style.OutlineLevel;
            if (!result.UseParsedParagraphDefaults && !result.ClearStyleTabStops && result.TabStops.Count == 0 && style.TabStops.Count > 0)
                result.ReplaceTabStops(style.TabStops);
            if (result.ShadingPattern == RtfShadingPattern.None) result.ShadingPattern = style.ShadingPattern;
            InheritBorder(result.TopBorder, style.TopBorder);
            InheritBorder(result.LeftBorder, style.LeftBorder);
            InheritBorder(result.BottomBorder, style.BottomBorder);
            InheritBorder(result.RightBorder, style.RightBorder);
            InheritBorder(result.BetweenBorder, style.BetweenBorder);
            if (!result.Frame.HasAnyValue) result.Frame.CopyFrom(style.Frame);
            if (!result.LegacyNumbering.HasAnyValue) result.LegacyNumbering.CopyFrom(style.LegacyNumbering);
        }
        if (result.UseParsedParagraphDefaults) {
            // A style reference in an RTF stream does not replace the active
            // paragraph's spacing state. Keep the source's nullable controls
            // intact and express implicit gaps and single spacing only in this view.
            if (result.SpacingBeforeAuto != true) result.SpaceBeforeTwips ??= 0;
            if (result.SpacingAfterAuto != true) result.SpaceAfterTwips ??= 0;
            if (!result.LineSpacingTwips.HasValue) {
                result.LineSpacingTwips = 240;
                result.LineSpacingMultiple = true;
            } else {
                result.LineSpacingMultiple ??= false;
            }
        }
        return result;
    }

    /// <summary>The frame a paragraph or style takes from this style and those it is based on, or null when none states one.</summary>
    internal RtfParagraphFrame? GetStyleFrame(int styleId) =>
        GetFormattingStyleChain(styleId, RtfStyleKind.Paragraph).Reverse().Select(static style => style.Frame).FirstOrDefault(static frame => frame.HasAnyValue);

    internal bool HasParagraphStyleSpacing(RtfParagraph paragraph, bool before) =>
        GetFormattingStyleChain(paragraph.StyleId ?? 0, RtfStyleKind.Paragraph)
            .Any(style => before ? style.SpaceBeforeTwips.HasValue : style.SpaceAfterTwips.HasValue);

    private RtfParagraph ApplyParagraphListFormatting(RtfParagraph paragraph) {
        if (paragraph.ListId == 0) {
            paragraph.ListKind = RtfListKind.None;
            paragraph.ListDefinitionId = null;
            return paragraph;
        }
        RtfListFormatting? list = ResolveListFormattingCore(paragraph);
        if (list != null) {
            paragraph.ListKind = list.Level.Kind;
            paragraph.ListId = list.InstanceId;
            paragraph.ListDefinitionId = list.DefinitionId;
            paragraph.ListLevel = list.LevelIndex;
            paragraph.LeftIndentTwips ??= list.Level.LeftIndentTwips;
            paragraph.FirstLineIndentTwips ??= list.Level.FirstLineIndentTwips;
        }
        return paragraph;
    }

    /// <summary>Returns an independent run copy with paragraph and character styles applied beneath direct formatting.</summary>
    public RtfRun ResolveRunFormatting(RtfParagraph paragraph, RtfRun run) {
        ArgumentNullException.ThrowIfNull(paragraph);
        ArgumentNullException.ThrowIfNull(run);
        var result = new RtfCloneContext().Clone(run)!;
        return ApplyRunInheritance(paragraph, result);
    }

    internal RtfRun GetRunFormatting(RtfParagraph paragraph, RtfRun run) => ApplyRunInheritance(paragraph, BindFormattingView(run.CopyFormattingView(), paragraph, run));

    private RtfRun ApplyRunInheritance(RtfParagraph paragraph, RtfRun result) {
        IEnumerable<RtfStyle> styles = GetFormattingStyleChain(result.StyleId, RtfStyleKind.Character).Reverse();
        if (!result.UseDefaultCharacterFormatting) styles = styles.Concat(GetFormattingStyleChain(paragraph.StyleId ?? 0, RtfStyleKind.Paragraph).Reverse());
        foreach (RtfStyle style in styles) {
            result.DirectBold ??= style.Bold;
            result.DirectItalic ??= style.Italic;
            result.DirectHidden ??= style.TextHidden;
            result.DirectUnderlineStyle ??= style.UnderlineStyle;
            result.FontSize ??= style.FontSize;
            result.FontId ??= style.FontId;
            result.ForegroundColorIndex ??= style.ForegroundColorIndex;
            result.HighlightColorIndex ??= style.HighlightColorIndex;
        }
        if (result.UseDefaultCharacterFormatting) {
            result.FontSize ??= OfficeLength.Points(12);
            result.FontId ??= Settings.DefaultFontId ?? Fonts.FirstOrDefault()?.Id;
            result.ForegroundColorIndex ??= 0;
            result.HighlightColorIndex ??= 0;
        }
        return result;
    }

    internal RtfTextDirection? ParagraphDirection(int? styleId) =>
        GetFormattingStyleChain(styleId ?? 0, RtfStyleKind.Paragraph).Reverse()
            .Select(style => style.ParagraphDirection).FirstOrDefault(direction => direction.HasValue) ?? Settings.Direction;

    // The stylesheet stores Start and End as physical sides. A derived style or
    // paragraph can change direction after that side has been chosen.
    internal (OfficeAlignment Alignment, RtfTextDirection? Direction)? InheritedAlignmentOverride(int styleId, RtfTextDirection? paragraphDirection) {
        RtfTextDirection? direction = Settings.Direction;
        RtfTextDirection? alignmentDirection = null;
        OfficeAlignment? alignment = null;
        foreach (RtfStyle style in GetFormattingStyleChain(styleId, RtfStyleKind.Paragraph)) {
            direction = style.ParagraphDirection ?? direction;
            if (style.Alignment.HasValue) {
                alignment = style.Alignment;
                alignmentDirection = direction;
            }
        }

        if (alignment is not (OfficeAlignment.Start or OfficeAlignment.End)) return null;
        bool wasRtl = alignmentDirection == RtfTextDirection.RightToLeft;
        bool isRtl = (paragraphDirection ?? direction) == RtfTextDirection.RightToLeft;
        if (isRtl == wasRtl) return null;
        return (alignment.Value, paragraphDirection ?? direction);
    }

    // Word stops at ten levels. Each paragraph and run walks its chain, so an endless one would make a small file slow.
    private const int MaxFormattingStyleDepth = 64;

    private Dictionary<(int Id, RtfStyleKind Kind), RtfStyle>? _styleIndex;

    private RtfStyle? FindStyle(int id, RtfStyleKind kind) {
        if (_styles.Count == 0) return null;
        Dictionary<(int Id, RtfStyleKind Kind), RtfStyle>? index = _styleIndex;
        if (index != null && index.TryGetValue((id, kind), out RtfStyle? indexed)) return indexed;
        if (index != null) return null;
        // The last definition wins. Adding a style or changing its kind starts a new index.
        index = new Dictionary<(int Id, RtfStyleKind Kind), RtfStyle>();
        foreach (RtfStyle style in _styles) {
            style.IndexOwner = this;
            index[(style.Id, style.Kind)] = style;
        }
        _styleIndex = index;
        return index.TryGetValue((id, kind), out RtfStyle? found) ? found : null;
    }

    internal void ResetStyleIndex() => _styleIndex = null;

    private IReadOnlyList<RtfStyle> GetFormattingStyleChain(int? id, RtfStyleKind kind) {
        var chain = new Stack<RtfStyle>();
        var visited = new HashSet<int>();
        while (id.HasValue && chain.Count < MaxFormattingStyleDepth && visited.Add(id.Value)) {
            RtfStyle? current = FindStyle(id.Value, kind);
            if (current == null) break;
            chain.Push(current);
            id = current.BasedOnStyleId;
        }
        return chain.ToArray();
    }

    private static void InheritBorder(RtfParagraphBorder target, RtfParagraphBorder source) {
        // A side that names its line stands on its own; one that states only a width, distance or colour changes the inherited line.
        if (target.DirectStyle.HasValue || !source.HasAnyValue) return;
        target.DirectStyle = source.DirectStyle;
        target.Width ??= source.Width;
        target.Space ??= source.Space;
        if (target.ColorIndex != null || target.Color != null) return;
        // A colour set in code has no table index until the document is bound.
        if (source.ColorIndex != null) target.ColorIndex = source.ColorIndex;
        else target.Color = source.Color;
    }
}
