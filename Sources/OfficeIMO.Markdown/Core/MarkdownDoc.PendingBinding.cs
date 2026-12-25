namespace OfficeIMO.Markdown;

public partial class MarkdownDocument {
    // Set while a parsed document's objects are not placed in the object tree yet. Nobody outside the
    // document holds one of them before they are read through it, and reading them places them first.
    private volatile MarkdownPendingBinding? _pendingBinding;

    private List<IMarkdownBlock> BoundBlocks {
        get {
            _pendingBinding?.Complete(duringRender: false);
            return _blockItems;
        }
    }

    internal void DeferBinding(string markdown, MarkdownLoadOptions? options) {
        var pending = new MarkdownPendingBinding(this, markdown, options);
        DeferSourceInformation(pending);
        _pendingBinding = pending;
    }

    /// <summary>Places the objects of a parsed document in its object tree when that was left for later.</summary>
    internal void CompletePendingBinding() => _pendingBinding?.Complete(duringRender: true);

    internal void ClearPendingBinding() => _pendingBinding = null;

    // HTML reads the blocks and inlines but not their place in the tree. While one thread renders without
    // it, others wait for the tree, so the cells that tables realize are created once.
    private StringBuilder RenderHtmlUnreported(MarkdownHtmlExportOptions options) {
        MarkdownPendingBinding? pending = _pendingBinding;
        if (pending == null || options.HasCallerRenderHooks || options.ExternalTextResolver != null || !pending.TryBeginRender()) {
            CompletePendingBinding();
            return HtmlRenderer.RenderOutput(this, options);
        }

        try {
            return HtmlRenderer.RenderOutput(this, options);
        } finally {
            pending.EndRender();
        }
    }
}

/// <summary>
/// The object tree and source information of a parsed document, left until something reads them. A
/// document that is only converted to HTML needs neither.
/// </summary>
internal sealed class MarkdownPendingBinding {
    private readonly MarkdownDocument _document;
    private readonly string _markdown;
    private readonly MarkdownLoadOptions? _options;
    private bool _completing;
    private bool _completed;
    private bool _rendering;

    internal MarkdownPendingBinding(MarkdownDocument document, string markdown, MarkdownLoadOptions? options) {
        _document = document;
        _markdown = markdown;
        _options = options;
    }

    /// <summary>Starts a render that reads the unplaced objects, unless another thread uses them.</summary>
    internal bool TryBeginRender() {
        if (!System.Threading.Monitor.TryEnter(this)) return false;
        if (_completed || _completing || _rendering) {
            System.Threading.Monitor.Exit(this);
            return false;
        }

        _rendering = true;
        return true;
    }

    internal void EndRender() {
        _rendering = false;
        System.Threading.Monitor.Exit(this);
    }

    /// <summary>Places the objects. The blocks a render reads itself do not need it.</summary>
    internal void Complete(bool duringRender) {
        lock (this) {
            if (_completed || _completing || (_rendering && !duringRender)) return;

            _completing = true;
            try {
                var objects = new MarkdownObjectSequence();
                MarkdownObjectTreeBinder.BindDocument(_document, syntaxTree: null, objects);
                MarkdownDeferredSourceCapture.DeferOrCapture(_document, _markdown, _options, objects);
                objects.Complete();
                _completed = true;
            } finally {
                _completing = false;
            }

            _document.ClearPendingBinding();
        }
    }
}
