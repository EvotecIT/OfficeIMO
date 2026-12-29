using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

internal static class HtmlRenderInputGuard {
    internal static void ValidateFormState(int? sourceCharacters, IHtmlDocument document, HtmlRenderOptions options, CancellationToken cancellationToken) {
        long liveCharacters = NativeFormState.GetValueCharacterCount(document, cancellationToken);
        if (liveCharacters == 0) return;
        long characters = liveCharacters + (sourceCharacters ?? (document.DocumentElement?.OuterHtml.Length ?? 0));
        if (characters > options.MaxInputCharacters)
            throw HtmlDomLimit.Exceeded(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded,
                "HTML source and retained form values exceeded the configured render limit.",
                nameof(HtmlRenderOptions.MaxInputCharacters), characters, options.MaxInputCharacters);
    }

    internal static void ValidateSource(string html, HtmlRenderOptions options) {
        if (html.Length <= options.MaxInputCharacters) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded,
            "HTML source length exceeded the configured render limit.",
            nameof(HtmlRenderOptions.MaxInputCharacters),
            html.Length,
            options.MaxInputCharacters);
    }

    /// <summary>Checks the node limit and returns the size the work limits scale with: the nodes, plus the tags inside frames.</summary>
    internal static int ValidateDocument(IHtmlDocument document, HtmlRenderOptions options, CancellationToken cancellationToken) {
        var limits = new HtmlDomLimitTracker(options.MaxHtmlNodes, null);
        var pending = new Stack<INode>();
        PushChildren(document, pending);
        int size = 0;
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            INode node = pending.Pop();
            limits.RecordNode();
            size++;
            if (node is IHtmlInlineFrameElement frame && frame.GetAttribute("srcdoc") is string content) {
                foreach (char character in content) if (character == '<') size++;
            }
            PushChildren(node, pending);
        }
        return size;
    }

    private static void PushChildren(INode node, Stack<INode> pending) {
        for (int index = node.ChildNodes.Length - 1; index >= 0; index--) {
            pending.Push(node.ChildNodes[index]);
        }
    }
}
