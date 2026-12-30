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

    /// <summary>Checks the node limit and returns the nodes of the page with all its frames, which the work limits scale with.</summary>
    internal static int MeasureDocument(IHtmlDocument document, HtmlRenderOptions options, CancellationToken cancellationToken) {
        var frames = new Stack<(string Content, int Depth)>();
        long nodes = CountNodes(document, new HtmlDomLimitTracker(options.MaxHtmlNodes, null), options.FrameDepth, frames, cancellationToken);
        while (frames.Count > 0) {
            (string content, int depth) = frames.Pop();
            if (depth > options.MaxFrameDepth) continue;
            // A frame checks its own node limit when it is drawn, so a hidden one never stops the page here.
            nodes += CountNodes(HtmlDocumentParser.ParseDocument("<!DOCTYPE html>" + content, cancellationToken), null, depth, frames, cancellationToken);
        }
        return (int)Math.Min(int.MaxValue, nodes);
    }

    internal static void ValidateDocument(IHtmlDocument document, HtmlRenderOptions options, CancellationToken cancellationToken) =>
        CountNodes(document, new HtmlDomLimitTracker(options.MaxHtmlNodes, null), 0, null, cancellationToken);

    private static long CountNodes(IHtmlDocument document, HtmlDomLimitTracker? limits, int depth,
        Stack<(string Content, int Depth)>? frames, CancellationToken cancellationToken) {
        var pending = new Stack<INode>();
        PushChildren(document, pending);
        long nodes = 0;
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            INode node = pending.Pop();
            limits?.RecordNode();
            nodes++;
            if (frames != null && node is IHtmlInlineFrameElement frame && frame.GetAttribute("srcdoc") is { Length: > 0 } content)
                frames.Push((content, depth + 1));
            PushChildren(node, pending);
        }
        return nodes;
    }

    private static void PushChildren(INode node, Stack<INode> pending) {
        for (int index = node.ChildNodes.Length - 1; index >= 0; index--) {
            pending.Push(node.ChildNodes[index]);
        }
    }
}
