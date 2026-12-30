using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;
using AngleSharp.Text;

namespace OfficeIMO.Html;

/// <summary>
/// Stops a parse once the tree is nested deeper than its limit. The parser searches its open elements for most start
/// tags, so deeply nested markup costs quadratic time before the finished tree can be checked.
/// </summary>
internal sealed class HtmlParseDepthGuard {
    private readonly int _maximumDepth;
    private readonly Func<int, Exception> _exceeded;
    private IElement? _previous;
    private Dictionary<INode, INode>? _templatesByContent;
    private int _uncheckedElements;

    private HtmlParseDepthGuard(int maximumDepth, Func<int, Exception> exceeded) {
        _maximumDepth = maximumDepth;
        _exceeded = exceeded;
        _uncheckedElements = maximumDepth;
    }

    /// <summary>Adds the check to parser options, keeping their other callbacks.</summary>
    internal static HtmlParseDepthGuard Configure(ref HtmlParserOptions options, int maximumDepth, Func<int, Exception> exceeded) {
        var guard = new HtmlParseDepthGuard(maximumDepth, exceeded);
        options.OnCreated += guard.OnCreated;
        return guard;
    }

    /// <summary>
    /// Forgets the finished tree. Clones of the document keep the parser, and with it this guard, so an element
    /// remembered here would keep the whole parsed tree alive for as long as any clone.
    /// </summary>
    internal void Release() {
        _previous = null;
        _templatesByContent = null;
    }

    private void OnCreated(IElement element, TextPosition position) {
        if (element is IHtmlTemplateElement template) (_templatesByContent ??= new Dictionary<INode, INode>())[template.Content] = template;
        // Each new element adds at most one level, so the ancestors are counted only when enough elements were
        // created to pass the limit. The parser attaches an element after this callback; the previous one is in place.
        if (--_uncheckedElements < 0 && _previous != null) {
            int depth = Depth(_previous);
            if (depth > _maximumDepth) throw _exceeded(depth);
            _uncheckedElements = _maximumDepth - depth;
        }
        _previous = element;
    }

    private int Depth(INode element) {
        int depth = 0;
        for (INode? node = element; node != null; node = node.Parent ?? TemplateOf(node)) {
            if (node is IElement) depth++;
        }
        return depth;
    }

    private INode? TemplateOf(INode content) =>
        _templatesByContent != null && _templatesByContent.TryGetValue(content, out INode? template) ? template : null;
}
