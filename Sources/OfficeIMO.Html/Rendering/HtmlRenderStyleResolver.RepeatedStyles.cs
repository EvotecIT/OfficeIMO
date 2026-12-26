using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    /// <summary>
    /// Resolves a table row or cell like <see cref="Resolve(IElement, double, HtmlRenderBoxStyle?, out WidthIndependentResolution?)"/>.
    /// The rows and cells of a table usually share their declarations and their parent's style, so an equal
    /// resolution that reported nothing is reused. A returned table-cell style is shared and must not change.
    /// </summary>
    internal HtmlRenderBoxStyle ResolveRepeated(IElement element, double containingWidth, HtmlRenderBoxStyle parent,
        RepeatedTableStyles repeated, out WidthIndependentResolution? widthIndependent) {
        if (!IsRepeatableTableBox(element)
            || parent.Display == "contents"
            || !_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) {
            return Resolve(element, containingWidth, parent, out widthIndependent);
        }

        HtmlRenderBoxStyle parentSource = repeated.SourceOf(parent);
        foreach (RepeatedTableStyles.Entry entry in repeated.Entries) {
            if (!ReferenceEquals(entry.DeclarationIdentity, computed.DeclarationIdentity)
                || !ReferenceEquals(entry.Parent, parentSource)
                || !entry.Width.Equals(containingWidth)
                || !entry.LocalName.Equals(element.LocalName, StringComparison.OrdinalIgnoreCase)
                || !SameFontSize(entry.FontSizeContext, computed.FontSizeContext)
                || !TryRestoreResolution(entry.Resolution)) continue;
            // Declarations without an effect aren't part of the shared ones.
            ReportUnimplementedProperties(element, computed);
            widthIndependent = entry.WidthIndependent ? entry.Resolution : null;
            return repeated.Reuse(entry.Style);
        }

        int diagnosticCount = _diagnostics.Count;
        HtmlRenderBoxStyle style = Resolve(element, containingWidth, parent, out widthIndependent);
        // A vector decoration also depends on the element's own text.
        if (repeated.Entries.Count < RepeatedTableStyles.MaximumEntries && _diagnostics.Count == diagnosticCount
            && !style.VectorTextDecoration && style.OverlineStyle == OfficeTextDecorationStyle.None
            && style.LineRelativeAlignRoot == null) {
            HtmlRenderBoxStyle source = style.Display == "table-cell" ? style : style.Clone();
            repeated.Entries.Add(new RepeatedTableStyles.Entry(computed.DeclarationIdentity, element.LocalName, parentSource,
                containingWidth, computed.FontSizeContext, source, widthIndependent ?? CaptureResolution(), widthIndependent != null));
            repeated.Track(style, source);
        }
        return style;
    }

    // Everything else about these elements reaches layout through their declarations; other attributes,
    // such as lang, width or align, can change the resolved style directly.
    private static bool IsRepeatableTableBox(IElement element) {
        if (element.LocalName is not ("tr" or "td" or "th")) return false;
        foreach (IAttr attribute in element.Attributes) {
            if (attribute.Name is not ("class" or "id" or "style" or "scope" or "colspan" or "rowspan" or "headers")) return false;
        }
        return true;
    }

    private static bool SameFontSize(HtmlFontSizeContext? left, HtmlFontSizeContext? right) =>
        left is not { } first ? right is null
            : right is { } second && first.Pixels.Equals(second.Pixels) && first.IsAbsolute == second.IsAbsolute
                && first.SoleGenericMonospace == second.SoleGenericMonospace
                && string.Equals(first.AbsoluteKeyword, second.AbsoluteKeyword, StringComparison.Ordinal);

    internal WidthIndependentResolution CaptureResolution() => new WidthIndependentResolution(_viewportWidth, _viewportHeight,
        _activeContainerWidth, _activeContainerHeight, _activeCharacterAdvance, _activeUprightVerticalText);

    /// <summary>The resolved row and cell styles of one table while its formatting structure is built.</summary>
    internal sealed class RepeatedTableStyles {
        // Tables with more distinct styles than this gain little from comparing against all of them.
        internal const int MaximumEntries = 16;
        private readonly Dictionary<HtmlRenderBoxStyle, HtmlRenderBoxStyle> _rowSources = new();

        internal List<Entry> Entries { get; } = new();

        /// <summary>Returns the retained style a row's style was copied from, so cells of equal rows share a parent.</summary>
        internal HtmlRenderBoxStyle SourceOf(HtmlRenderBoxStyle style) =>
            _rowSources.TryGetValue(style, out HtmlRenderBoxStyle? source) ? source : style;

        internal HtmlRenderBoxStyle Reuse(HtmlRenderBoxStyle source) {
            // A cell remembers its resolved style and gives a copy to callers that adjust it.
            if (source.Display == "table-cell") return source;
            HtmlRenderBoxStyle copy = source.Clone();
            Track(copy, source);
            return copy;
        }

        internal void Track(HtmlRenderBoxStyle copy, HtmlRenderBoxStyle source) {
            if (copy.Display == "table-row") _rowSources[copy] = source;
        }

        internal sealed class Entry {
            internal Entry(object declarationIdentity, string localName, HtmlRenderBoxStyle parent, double width,
                HtmlFontSizeContext? fontSizeContext, HtmlRenderBoxStyle style, WidthIndependentResolution resolution, bool widthIndependent) {
                DeclarationIdentity = declarationIdentity;
                LocalName = localName;
                Parent = parent;
                Width = width;
                FontSizeContext = fontSizeContext;
                Style = style;
                Resolution = resolution;
                WidthIndependent = widthIndependent;
            }

            internal object DeclarationIdentity { get; }
            internal string LocalName { get; }
            internal HtmlRenderBoxStyle Parent { get; }
            internal double Width { get; }
            internal HtmlFontSizeContext? FontSizeContext { get; }
            internal HtmlRenderBoxStyle Style { get; }
            internal WidthIndependentResolution Resolution { get; }
            internal bool WidthIndependent { get; }
        }
    }
}
