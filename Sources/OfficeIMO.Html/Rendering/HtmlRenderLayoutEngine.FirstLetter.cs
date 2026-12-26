using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void ApplyFirstLetterStyle(
        IElement? formattingContainer,
        double width,
        HtmlRenderBoxStyle parentStyle,
        List<HtmlInlineRun> runs) {
        if (formattingContainer == null
            || !TryResolveFirstLetterStyle(formattingContainer, width, parentStyle, out _)) return;

        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            HtmlInlineRun run = runs[runIndex];
            if (IsInlineTextTransformContextMarker(run)) continue;
            if (run.AtomicBlock != null) return;
            if (run.Text.Length == 0) continue;
            if (!TryFindFirstLetterBounds(run.Text, run.Style.PreserveWhitespace, out int start, out int end,
                    out bool firstLineBlocked)) {
                if (firstLineBlocked) return;
                continue;
            }
            string prefix = run.Text.Substring(0, start);
            string firstLetter = run.Text.Substring(start, end - start);
            string suffix = run.Text.Substring(end);
            var replacement = new List<HtmlInlineRun>(3);
            HtmlInlineRun? prefixRun = prefix.Length > 0 ? run.CloneText(prefix, prefix, run.Style) : null;
            if (prefixRun != null) replacement.Add(prefixRun);
            if (!TryResolveFirstLetterStyle(formattingContainer, width, ResolveFirstLetterParentStyle(formattingContainer, width, parentStyle, run.Style),
                    out HtmlRenderBoxStyle letterStyle)) return;
            if (run.IsTextTransformContextOnly && letterStyle.Font.Size > 0D) {
                ReportUnsupportedComplexTextShaping(firstLetter, run.OwnerElement ?? formattingContainer, letterStyle, run.Source);
            }
            if (IsFloatedFirstLetter(letterStyle)) {
                // Text before the letter keeps its place ahead of it in reading order.
                AssignLogicalTextOrders(prefixRun == null ? runs.Take(runIndex) : runs.Take(runIndex).Append(prefixRun));
                replacement.Add(CreateFirstLetterFloat(formattingContainer, run, firstLetter, letterStyle, parentStyle, width,
                    runIndex + replacement.Count));
            } else {
                replacement.Add(run.CloneText(firstLetter, firstLetter, letterStyle, isFirstLetter: true));
            }
            if (suffix.Length > 0) replacement.Add(run.CloneText(suffix, suffix, run.Style));
            runs.RemoveAt(runIndex);
            runs.InsertRange(runIndex, replacement);
            return;
        }
    }

    private static bool IsFloatedFirstLetter(HtmlRenderBoxStyle letterStyle) =>
        letterStyle.FloatSide is "left" or "right" && letterStyle.Font.Size > 0D;

    /// <summary>Tells whether a block's first letter leaves the line as a float that later lines wrap around.</summary>
    private bool HasFloatedFirstLetter(IElement element, HtmlRenderBoxStyle style) =>
        HtmlRenderStyleResolver.IsBlockElement(element, style)
        && _computedStyles.TryGetPseudoStyle(element, HtmlPseudoElementKind.FirstLetter, out HtmlComputedStyle computed)
        && FloatsFirstLetter(computed);

    /// <summary>Tells whether an element contributes floats to the flow around it, from its content or its own first letter.</summary>
    private bool ContainsFloats(IElement element, double width, HtmlRenderBoxStyle style, int depth) =>
        ContainsFloatingDescendant(element, width, style, depth)
        || MayHaveFloatingElements() && HasFloatedFirstLetter(element, style);

    /// <summary>Lays the letter out as its own shrink-to-fit box and returns the float that carries it.</summary>
    private HtmlInlineRun CreateFirstLetterFloat(
        IElement formattingContainer,
        HtmlInlineRun run,
        string firstLetter,
        HtmlRenderBoxStyle letterStyle,
        HtmlRenderBoxStyle parentStyle,
        double width,
        int fragmentOrder) {
        letterStyle = TrimInitialLetter(letterStyle, firstLetter);
        string source = DescribePseudoSource(formattingContainer, HtmlPseudoElementKind.FirstLetter);
        // The outer box owns background, borders and spacing, so its text leaves its inline ancestors.
        HtmlInlineRun letter = run.CloneText(firstLetter, firstLetter, letterStyle, detachInlineAncestors: true);
        if (ShouldAssignNavigationNode(parentStyle)) {
            letter.AssignSemanticNode(parentStyle.SemanticRole, GetSemanticNodeId(formattingContainer),
                semanticFragmentOrder: fragmentOrder);
        }
        HtmlRenderFlowBlock box = CreateInlineRunBox(formattingContainer, letterStyle, new List<HtmlInlineRun> { letter }, source, width);
        // The float still paints inside the inline element its letter came from, with that element's opacity, order and offset.
        return new HtmlInlineRun(box, letterStyle, run.LinkUri, source, letterStyle.FloatSide, letterStyle.ClearSide,
            run.OwnerElement ?? formattingContainer, run.PaintOffsetX, run.PaintOffsetY) { IsFirstLetter = true };
    }

    /// <summary>Resolves the space a floated first letter takes beside the text when its block is sized from its content.</summary>
    private double ResolveFirstLetterFloatWidth(string firstLetter, HtmlRenderBoxStyle letterStyle, double containingWidth) {
        letterStyle = TrimInitialLetter(letterStyle, firstLetter);
        List<HtmlInlineRun> runs = ApplyScopedFontFallbacks(new List<HtmlInlineRun> {
            new HtmlInlineRun(firstLetter, letterStyle, null, "intrinsic-text")
        });
        return letterStyle.MarginLeft + ResolveInlineRunBoxWidth(runs, letterStyle, containingWidth) + letterStyle.MarginRight;
    }

    private bool TryFindFirstLetterBounds(string text, bool preserveWhitespace, out int start, out int end,
        out bool firstLineBlocked) {
        start = end = 0;
        firstLineBlocked = false;
        TextElementEnumerator enumerator = StringInfo.GetTextElementEnumerator(text);
        int examined = 0;
        bool MoveNext() {
            if (!enumerator.MoveNext()) return false;
            ChargeLayoutOperation("first-letter scanning");
            if ((++examined & 0xFF) == 0) CheckCancellation();
            return true;
        }

        if (!MoveNext()) return false;
        while (string.IsNullOrWhiteSpace(enumerator.GetTextElement())) {
            string whitespace = enumerator.GetTextElement();
            if (whitespace.IndexOf('\u2028') >= 0
                || preserveWhitespace && (whitespace.IndexOf('\n') >= 0 || whitespace.IndexOf('\r') >= 0)) {
                firstLineBlocked = true;
                return false;
            }
            if (!MoveNext()) return false;
        }
        start = enumerator.ElementIndex;
        while (IsFirstLetterPunctuation(enumerator.GetTextElement())) {
            if (!MoveNext()) {
                end = text.Length;
                return true;
            }
        }
        if (!MoveNext()) {
            end = text.Length;
            return true;
        }
        while (IsFirstLetterPunctuation(enumerator.GetTextElement())) {
            if (!MoveNext()) {
                end = text.Length;
                return true;
            }
        }
        end = enumerator.ElementIndex;
        return end > start;
    }

    // ::first-letter lies inside ::first-line, so its text carries that line's styles before the letter's own apply.
    private HtmlRenderBoxStyle ResolveFirstLetterParentStyle(IElement formattingContainer, double width,
        HtmlRenderBoxStyle parentStyle, HtmlRenderBoxStyle textStyle) =>
        TryCreateFirstLineStyles(formattingContainer, width, parentStyle, out FirstLineStyles styles) ? styles.Resolve(textStyle) : textStyle;

    // The fictional first-letter box abuts the selected text, including text in
    // an inline descendant. Its inherited font must therefore come from that run.
    private bool TryResolveFirstLetterStyle(
        IElement formattingContainer,
        double width,
        HtmlRenderBoxStyle inheritedStyle,
        out HtmlRenderBoxStyle letterStyle) {
        if (!_styleResolver.TryResolvePseudo(formattingContainer, HtmlPseudoElementKind.FirstLetter,
                width, inheritedStyle, out letterStyle)) return false;
        letterStyle.Language = inheritedStyle.Language;
        ApplyInitialLetter(formattingContainer, letterStyle, inheritedStyle);
        return true;
    }

    private static bool IsFirstLetterPunctuation(string textElement) {
        if (string.IsNullOrEmpty(textElement)) return false;
        UnicodeCategory category = char.GetUnicodeCategory(textElement, 0);
        return category == UnicodeCategory.OpenPunctuation
            || category == UnicodeCategory.ClosePunctuation
            || category == UnicodeCategory.InitialQuotePunctuation
            || category == UnicodeCategory.FinalQuotePunctuation
            || category == UnicodeCategory.OtherPunctuation;
    }
}
