namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    [ThreadStatic]
    private static DeferredTextCheck? t_deferredTextCheck;

    private sealed class DeferredTextCheck {
        internal bool HasFindings { get; set; }
    }

    /// <summary>
    /// Checks the text of a deferred canvas while it is laid out. A finding can choose fonts for the whole document or stop the
    /// output, which layout can't do any more, so it throws <see cref="DeferredTextCheckException"/> and leaves no trace.
    /// </summary>
    internal static void CheckDeferredText(PdfCanvasBlock canvas, IReadOnlyList<PdfCanvasItem> items, PdfCreateOptions options,
        System.Threading.CancellationToken cancellationToken) {
        if (HasTextFindings(items, options, cancellationToken)) throw new DeferredTextCheckException();
        canvas.AwaitsTextCheck = false;
    }

    /// <summary>Whether checking the text finds anything, including text that still needs fonts chosen for the whole document.</summary>
    private static bool HasTextFindings(IReadOnlyList<PdfCanvasItem> items, PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
        var check = new DeferredTextCheck();
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        var unresolved = new Dictionary<PdfCreateOptions, Dictionary<string, HashSet<string>>>();
        (DeferredTextCheck? Check, Dictionary<PdfCreateOptions, Dictionary<string, HashSet<string>>>? Unresolved) previous =
            (t_deferredTextCheck, t_unresolvedScriptText);
        (t_deferredTextCheck, t_unresolvedScriptText) = (check, unresolved);
        try {
            AnalyzeCanvasItems(items, options, PdfStandardFontMapper.GetFontFamily(options.DefaultFont), diagnostics, string.Empty, cancellationToken);
        } finally {
            (t_deferredTextCheck, t_unresolvedScriptText) = previous;
        }
        return check.HasFindings || diagnostics.Count > 0 || unresolved.Count > 0;
    }

    /// <summary>Runs the whole text check with the deferred canvases in it, after layout found text that needs it.</summary>
    internal void CheckTextWithDeferredCanvases(System.Threading.CancellationToken cancellationToken) {
        foreach (PdfCanvasBlock canvas in _blocks.SelectMany(PdfFootnoteTraversal.Descendants).OfType<PdfCanvasBlock>()) canvas.AwaitsTextCheck = false;
        ThrowIfTextEncodingPreflightFails(cancellationToken);
    }

    /// <summary>Ends a layout whose deferred text has to go through the document's own check first.</summary>
    internal sealed class DeferredTextCheckException : Exception {
        internal DeferredTextCheckException() : base("The text of a deferred page needs the document's text check before layout.") {
        }
    }
}
