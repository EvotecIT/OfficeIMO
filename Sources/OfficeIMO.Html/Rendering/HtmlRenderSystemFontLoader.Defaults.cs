using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class HtmlRenderSystemFontLoader {
    private readonly record struct DefaultFontVisibility(bool Blocked, bool PaintVisible, bool ZeroFont) {
        internal static DefaultFontVisibility Visible => new(false, true, false);
        internal bool CanPaint => !Blocked && PaintVisible && !ZeroFont;
    }

    /// <summary>One inherited font request, shared by the descendants that keep it.</summary>
    private sealed class InheritedFont {
        internal InheritedFont(string families, OfficeFontFaceDescriptor descriptor) {
            Families = families;
            Descriptor = descriptor;
        }

        internal string Families { get; }
        internal OfficeFontFaceDescriptor Descriptor { get; }
    }

    private sealed class FontAncestor {
        internal FontAncestor(IElement element, int index, InheritedFont font, DefaultFontVisibility visibility) {
            Element = element;
            Index = index;
            Font = font;
            Visibility = visibility;
        }

        internal IElement Element { get; }
        internal int Index { get; }
        internal InheritedFont Font { get; }
        internal DefaultFontVisibility Visibility { get; }
        /// <summary>Pseudo-element styles of the open block that also apply to text in its inline descendants.</summary>
        internal BlockTextStyles? BlockText { get; set; }
    }

    private sealed class BlockTextStyles {
        internal HtmlComputedStyle? FirstLetter { get; set; }
        internal InheritedFont? FirstLineFont { get; set; }
        internal HtmlComputedStyle? FirstLine { get; set; }
    }

    /// <summary>Filters default host requests before loading, while allowing a visible child of hidden text.</summary>
    private static DefaultFontVisibility ResolveDefaultFontVisibility(IElement element, HtmlComputedStyle computed,
        DefaultFontVisibility parent, HtmlDisclosureState disclosures, bool layoutOnly = false) {
        string tag = element.LocalName;
        bool blocked = parent.Blocked || disclosures.IsClosedChild(element)
            || tag is "head" or "style" or "script" or "template" or "noscript" or "meta" or "link" or "title" or "base"
            || tag == "input" && string.Equals(element.GetAttribute("type"), "hidden", StringComparison.OrdinalIgnoreCase)
            || HtmlRenderStyleResolver.ResolveDisplay(element, computed.GetValue("display")) == "none"
            || !layoutOnly && IsZeroOpacity(computed.GetValue("opacity"));
        string visibility = computed.GetValue("visibility").Trim().ToLowerInvariant();
        bool paintVisible = visibility is "" or "inherit" or "unset" ? parent.PaintVisible
            : visibility is not ("hidden" or "collapse");
        string fontSize = computed.GetValue("font-size").Trim();
        bool zeroFont = fontSize.Length == 0 || fontSize is "inherit" or "unset"
            ? parent.ZeroFont : IsAbsoluteZeroFontSize(fontSize);
        return new DefaultFontVisibility(blocked, paintVisible, zeroFont);
    }

    private static bool IsZeroOpacity(string value) {
        string number = value.Trim();
        if (number.EndsWith("%", StringComparison.Ordinal)) number = number.Substring(0, number.Length - 1);
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double opacity)
            && opacity <= 0D;
    }

    // Missing relative bases deliberately fail rather than guessing that a CSS
    // expression which happens to be zero at one arbitrary size is always zero.
    private static bool IsAbsoluteZeroFontSize(string value) {
        // Elements usually share one computed font size, so the last answer settles most of them
        // without building another length context. The answer depends only on the text.
        if (string.Equals(_lastZeroFontSizeValue, value, StringComparison.Ordinal)) return _lastZeroFontSizeResult;
        bool zero = HtmlRenderCssValues.TryLength(value, double.NaN, double.NaN, double.NaN, out double size) && size == 0D;
        _lastZeroFontSizeValue = value;
        _lastZeroFontSizeResult = zero;
        return zero;
    }

    [ThreadStatic] private static string? _lastZeroFontSizeValue;
    [ThreadStatic] private static bool _lastZeroFontSizeResult;

    private static bool HasDirectDefaultFontText(IElement element, HtmlComputedStyle computed, HtmlDisclosureState disclosures) {
        if (element.NamespaceUri != "http://www.w3.org/1999/xhtml") return false;
        INodeList children = element.ChildNodes;
        for (int index = 0; index < children.Length; index++) {
            if (children[index] is IText text && !string.IsNullOrWhiteSpace(text.Data) && !disclosures.IsClosedChild(text)) return true;
        }
        if (element.LocalName == "li" && !computed.GetValue("list-style-type").Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        if (element.LocalName == "img" && !string.IsNullOrWhiteSpace(element.GetAttribute("alt"))) return true;
        return element.LocalName == "input" && (!string.IsNullOrEmpty(element.GetAttribute("value"))
            || !string.IsNullOrEmpty(element.GetAttribute("placeholder"))
            || string.Equals(element.GetAttribute("type"), "submit", StringComparison.OrdinalIgnoreCase)
            || string.Equals(element.GetAttribute("type"), "reset", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Finds the first supplied prefix that covers the element's actual text requirements.</summary>
    private static int FindCoveredSuppliedPrefix(IElement element, string families,
        OfficeFontFaceDescriptor descriptor, OfficeFontFaceCollection fonts, ISet<string> suppliedFamilies,
        Dictionary<string, string> suppliedPrefixes, HtmlDisclosureState disclosures, HtmlComputedStyle computed,
        Lazy<HtmlCounterStyleRegistry> counterStyles, CancellationToken cancellationToken) {
        IReadOnlyList<string> parsed = fonts.GetParsedFamilyNames(families);
        for (int index = 0; index < parsed.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!suppliedFamilies.Contains(parsed[index])) continue;
            // Elements inherit one stack, whose first supplied family is almost always the answer.
            bool leading = index == 0;
            if (!leading || !suppliedPrefixes.TryGetValue(parsed[0], out string? prefix)) {
                prefix = string.Join(",", parsed.Take(index + 1).Select(OfficeFontFamilyParser.Quote));
                if (leading) suppliedPrefixes.Add(parsed[0], prefix);
            }
            if (ScopedFacesCoverDirectText(element, prefix, descriptor, fonts, suppliedFamilies,
                    disclosures, computed, counterStyles, cancellationToken)) return index;
        }
        return int.MaxValue;
    }

    /// <summary>Keeps a covered caller-owned CSS prefix from causing unused default host discovery.</summary>
    private static bool ScopedFacesCoverDirectText(IElement element, string families,
        OfficeFontFaceDescriptor descriptor, OfficeFontFaceCollection fonts, ISet<string> suppliedFamilies,
        HtmlDisclosureState disclosures, HtmlComputedStyle computed, Lazy<HtmlCounterStyleRegistry> counterStyles,
        CancellationToken cancellationToken) {
        IReadOnlyList<string> requestedFamilies = fonts.GetParsedFamilyNames(families);
        bool found = false;
        INodeList children = element.ChildNodes;
        for (int index = 0; index < children.Length; index++) {
            if (children[index] is not IText text) continue;
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text.Data) || disclosures.IsClosedChild(text)) continue;
            found = true;
            if (!Covers(text.Data)) return false;
        }
        if (element.LocalName is "input" or "img") {
            string? value = element.LocalName == "img" ? element.GetAttribute("alt") : element.GetAttribute("value");
            if (string.IsNullOrEmpty(value)) value = element.GetAttribute("placeholder");
            if (!string.IsNullOrEmpty(value)) {
                found = true;
                if (!Covers(value!)) return false;
            }
        }
        if (element.LocalName == "li") {
            string style = computed.GetValue("list-style-type").Trim();
            if (!style.Equals("none", StringComparison.OrdinalIgnoreCase)) {
                bool ordered = element.ParentElement?.LocalName == "ol";
                if (style.Length == 0) style = HtmlListSemantics.ResolveDefaultMarkerStyle(element);
                int ordinal = counterStyles.Value.TryResolveListOrdinal(element, out int resolved) ? resolved : 1;
                cancellationToken.ThrowIfCancellationRequested();
                string marker = counterStyles.Value.FormatListMarker(ordinal, style, ordered, out _);
                if (marker.Length > 0) {
                    found = true;
                    if (!Covers(marker)) return false;
                }
            }
        }
        return found;

        bool Covers(string value) {
            foreach (OfficeFontFallbackRun run in fonts.PlanFallbackRuns(value, families, descriptor)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!fonts.TryResolveFaceForText(run.Text, run.FamilyRequest, out OfficeFontFace? face, descriptor)
                    || face == null || !suppliedFamilies.Contains(face.FamilyName)) return false;
                // Global fallback planning must not prove coverage of an earlier CSS prefix.
                if (!requestedFamilies.Any(family => OfficeFontFaceCollection.MatchesFamily(face, family))) return false;
            }
            return true;
        }
    }

    private static bool CanPaintDefaultPseudo(HtmlComputedStyle pseudo, DefaultFontVisibility parent) {
        string visibility = pseudo.GetValue("visibility").Trim().ToLowerInvariant();
        bool paintVisible = visibility is "" or "inherit" or "unset" ? parent.PaintVisible
            : visibility is not ("hidden" or "collapse");
        string fontSize = pseudo.GetValue("font-size").Trim();
        bool zeroFont = fontSize.Length == 0 || fontSize is "inherit" or "unset"
            ? parent.ZeroFont : IsAbsoluteZeroFontSize(fontSize);
        return !parent.Blocked && paintVisible && !zeroFont
            && !pseudo.GetValue("display").Trim().Equals("none", StringComparison.OrdinalIgnoreCase)
            && !IsZeroOpacity(pseudo.GetValue("opacity"));
    }

    private static bool TryGetDefaultPseudoRequest(IElement element, HtmlPseudoElementKind kind,
        HtmlComputedStyle pseudo, out bool needsText) {
        needsText = kind is HtmlPseudoElementKind.FirstLine or HtmlPseudoElementKind.FirstLetter;
        if (needsText) return true;
        if (kind == HtmlPseudoElementKind.Marker)
            return !pseudo.GetValue("content").Trim().Equals("none", StringComparison.OrdinalIgnoreCase);
        if (kind == HtmlPseudoElementKind.Placeholder)
            return string.IsNullOrEmpty(element.GetAttribute("value")) && !string.IsNullOrEmpty(element.GetAttribute("placeholder"));
        string content = pseudo.GetValue("content").Trim();
        return content.Length > 0 && !content.Equals("none", StringComparison.OrdinalIgnoreCase)
            && !content.Equals("normal", StringComparison.OrdinalIgnoreCase)
            && content is not ("''" or "\"\"");
    }
}
