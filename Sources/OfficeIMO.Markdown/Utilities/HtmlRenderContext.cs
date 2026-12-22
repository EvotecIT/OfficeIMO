namespace OfficeIMO.Markdown;

/// <summary>
/// Ambient render context so nested blocks (quotes/details/lists) can obey HTML rendering policies.
/// </summary>
/// <remarks>The pushes return the disposer structs themselves, so a <c>using</c> does not box them.</remarks>
internal static class HtmlRenderContext {
    // One immutable scope holds everything a render sets, because each flowing value costs a new execution context.
    private static readonly System.Threading.AsyncLocal<Scope?> s_scope = new();
    private static readonly System.Threading.AsyncLocal<int> s_RenderListItemAttributesDepth = new();

    internal static MarkdownHtmlExportOptions? Options => s_scope.Value?.Options;
    internal static HtmlFootnoteRenderState? Footnotes => s_scope.Value?.Footnotes;
    internal static MarkdownBodyRenderContext? BodyContext => s_scope.Value?.BodyContext;
    internal static bool RenderListItemAttributes => s_RenderListItemAttributesDepth.Value > 0;

    /// <summary>Starts a render scope. Without <paramref name="bodyContext"/> the one of the surrounding scope stays in use.</summary>
    internal static Popper Push(MarkdownHtmlExportOptions options, HtmlFootnoteRenderState? footnotes = null, MarkdownBodyRenderContext? bodyContext = null) {
        var prior = s_scope.Value;
        s_scope.Value = new Scope(options, footnotes, bodyContext ?? prior?.BodyContext);
        return new Popper(prior);
    }

    internal static RenderListItemAttributesPopper PushRenderListItemAttributes() {
        s_RenderListItemAttributesDepth.Value++;
        return new RenderListItemAttributesPopper();
    }

    internal sealed class Scope {
        internal readonly MarkdownHtmlExportOptions Options;
        internal readonly HtmlFootnoteRenderState? Footnotes;
        internal readonly MarkdownBodyRenderContext? BodyContext;

        internal Scope(MarkdownHtmlExportOptions options, HtmlFootnoteRenderState? footnotes, MarkdownBodyRenderContext? bodyContext) {
            Options = options;
            Footnotes = footnotes;
            BodyContext = bodyContext;
        }
    }

    internal readonly struct Popper : IDisposable {
        private readonly Scope? _prior;

        public Popper(Scope? prior) {
            _prior = prior;
        }

        public void Dispose() {
            s_scope.Value = _prior;
        }
    }

    internal readonly struct RenderListItemAttributesPopper : IDisposable {
        public void Dispose() {
            var current = s_RenderListItemAttributesDepth.Value;
            s_RenderListItemAttributesDepth.Value = current > 0 ? current - 1 : 0;
        }
    }
}
