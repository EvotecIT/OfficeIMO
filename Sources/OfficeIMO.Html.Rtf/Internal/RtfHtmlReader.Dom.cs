using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlReader {
    internal static void ValidateDomLimits(IHtmlDocument htmlDocument, HtmlRtfExportOptions options) {
        HtmlDomLimitTracker? limits = HtmlDomLimitTracker.Create(options.MaxHtmlNodes, options.MaxHtmlDepth);
        if (limits == null) return;
        try {
            ValidateNode(
                HtmlDocumentParser.GetConversionRoot(htmlDocument, useBodyContentsOnly: false),
                limits,
                depth: 0);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
            ThrowLimitExceeded(options, exception);
        }
    }

    private static void ReadDom(IHtmlDocument htmlDocument, HtmlRtfExportOptions options, RtfDocument document, bool sourceLimitsValidated) {
        Uri? effectiveBaseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(htmlDocument, options.BaseUri);
        var context = new ReadContext(document, options, effectiveBaseUri);
        HtmlDomLimitTracker? limits = sourceLimitsValidated
            ? null
            : HtmlDomLimitTracker.Create(options.MaxHtmlNodes, options.MaxHtmlDepth);
        try {
            TraverseNode(HtmlDocumentParser.GetConversionRoot(htmlDocument, useBodyContentsOnly: false), context, limits, depth: 0);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Html) {
            ThrowLimitExceeded(options, exception);
        }

        context.TrimEmptyTrailingParagraph();
        context.CompleteHeaderFooterOwnership();
    }

    private static void ValidateNode(INode node, HtmlDomLimitTracker limits, int depth) {
        if (node is IText) {
            limits.RecordNode();
            return;
        }

        if (node is IElement) {
            limits.RecordElementStart(depth + 1);
            foreach (INode child in node.ChildNodes) {
                ValidateNode(child, limits, depth + 1);
            }
            return;
        }

        foreach (INode child in node.ChildNodes) {
            ValidateNode(child, limits, depth);
        }
    }

    private static void TraverseNode(INode node, ReadContext context, HtmlDomLimitTracker? limits, int depth) {
        if (node is IText text) {
            limits?.RecordNode();
            context.AppendText(text.Data);
            return;
        }

        if (node is IElement element) {
            string name = element.LocalName;
            bool closes = !HtmlDomElementFacts.IsVoidElement(name);
            limits?.RecordElementStart(depth + 1);
            if (element.LocalName == "span" && element.GetAttribute("data-officeimo-rtf-list-marker") == "true") {
                if (limits != null) foreach (INode child in element.ChildNodes) ValidateNode(child, limits, depth + 1);
                return;
            }
            context.Start(element);
            foreach (INode child in element.ChildNodes) {
                TraverseNode(child, context, limits, depth + 1);
            }

            if (closes) {
                context.End(name);
            }

            return;
        }

        foreach (INode child in node.ChildNodes) {
            TraverseNode(child, context, limits, depth);
        }
    }

    private static void ThrowLimitExceeded(HtmlRtfExportOptions options, OfficeLimitExceededException exception) {
        var rtfException = HtmlRtfLimit.Exceeded(
            exception.Code!,
            exception.Message,
            exception.LimitName,
            exception.Actual,
            exception.Limit,
            exception.Detail);
        options.AddDiagnostic(exception.Code!, exception.Message, exception.LimitName, rtfException, HtmlRtfConversionDiagnosticSeverity.Error, RtfConversionAction.Blocked);
        throw rtfException;
    }
}
