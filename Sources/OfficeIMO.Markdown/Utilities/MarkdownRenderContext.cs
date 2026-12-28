namespace OfficeIMO.Markdown;

/// <summary>
/// Ambient render context so nested markdown renderers can honor active markdown write options.
/// </summary>
internal static class MarkdownRenderContext {
    // One ambient value holds the options and the context, so entering or reading them is one lookup.
    private static readonly System.Threading.AsyncLocal<Scope?> s_scope = new();

    internal static MarkdownSaveOptions? Options => s_scope.Value?.Options;
    internal static MarkdownWriteContext? WriteContext => s_scope.Value?.WriteContext;
    internal static void ThrowIfCancellationRequested() => WriteContext?.CancellationToken.ThrowIfCancellationRequested();

    internal static IDisposable Push(MarkdownSaveOptions options) => Push(new Scope(options, writeContext: null));

    internal static IDisposable Push(MarkdownWriteContext context) => Push(new Scope(context.Options, context));

    /// <summary>Writes with the defaults until disposed, whatever document is being written.</summary>
    internal static IDisposable? Suspend() => s_scope.Value == null ? null : Push((Scope?)null);

    private static Popper Push(Scope? scope) {
        var popper = new Popper(s_scope.Value);
        s_scope.Value = scope;
        return popper;
    }

    private sealed class Scope {
        internal Scope(MarkdownSaveOptions? options, MarkdownWriteContext? writeContext) {
            Options = options;
            WriteContext = writeContext;
        }

        internal MarkdownSaveOptions? Options { get; }
        internal MarkdownWriteContext? WriteContext { get; }
    }

    private sealed class Popper : System.IDisposable {
        private readonly Scope? _prior;

        internal Popper(Scope? prior) => _prior = prior;

        public void Dispose() => s_scope.Value = _prior;
    }
}
