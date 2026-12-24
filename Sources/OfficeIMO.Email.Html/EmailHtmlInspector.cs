using System.Globalization;
using AngleSharp.Html.Dom;
using OfficeIMO.ContentSafety;

namespace OfficeIMO.Email;

/// <summary>
/// Reads links and hidden text from an email HTML body for <see cref="EmailExplainer"/>. Set it as
/// <see cref="EmailExplanationOptions.HtmlInspector"/>. It never loads a resource and does not change the body.
/// </summary>
public sealed class EmailHtmlInspector : IEmailHtmlInspector {
    private const int MaxHiddenTextFindings = 10000;
    private const int MaxLinkTextCharacters = 1000;
    private const int MaxLinkTextNodes = 1000;

    /// <inheritdoc />
    public EmailHtmlInspection Inspect(string html, int maxLinks, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxLinks);
        cancellationToken.ThrowIfCancellationRequested();
        var links = new List<EmailHtmlLink>();
        var hiddenText = new List<EmailHtmlHiddenText>();
        string? incompleteReason = null;
        try {
            CollectLinks(html, maxLinks, links, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeContentSafetyReport report = HtmlContentSafety.Inspect(html, new OfficeContentSafetyOptions {
                MaxCharacters = Math.Max(1, html.Length),
                MaxFindings = MaxHiddenTextFindings,
                IncludeNonPrimaryContent = false
            });
            foreach (OfficeContentSafetyFinding finding in report.Findings) {
                if (finding.Kind == OfficeContentConcealmentKind.NonPrimaryContent) continue;
                hiddenText.Add(new EmailHtmlHiddenText(finding.Kind.ToString(), finding.TextPreview, finding.TextLength, TrimDocument(finding.Location), finding.IsInstructionLike));
            }
        } catch (OfficeLimitExceededException exception) when (exception.LimitName == nameof(OfficeContentSafetyOptions.MaxFindings)) {
            incompleteReason = "The HTML body has more than " + MaxHiddenTextFindings.ToString("N0", CultureInfo.InvariantCulture) +
                " pieces of hidden text, too many to list.";
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or NotSupportedException) {
            incompleteReason = "The HTML body is too complex or damaged to be checked completely.";
        }
        return new EmailHtmlInspection(links, hiddenText, incompleteReason);
    }

    private static void CollectLinks(string html, int maxLinks, List<EmailHtmlLink> links, CancellationToken cancellationToken) {
        HtmlLoadOptions options = HtmlLoadOptions.UntrustedDefaults;
        options.IncludeNormalizedHtml = false;
        options.BodyContentsOnly = false;
        IHtmlDocument document = HtmlConversionDocument.Parse(html, options, cancellationToken).CreateSourceDocumentForConversion();
        Uri? baseUri = Uri.TryCreate(document.QuerySelector("base[href]")?.GetAttribute("href")?.Trim(), UriKind.Absolute, out Uri? declared)
            ? declared : null;
        foreach (IElement element in document.All) {
            if (element.LocalName is not ("a" or "area")) continue;
            cancellationToken.ThrowIfCancellationRequested();
            string? target = (element.GetAttribute("href") ?? element.GetAttribute("xlink:href"))?.Trim();
            if (string.IsNullOrEmpty(target) || target![0] == '#') continue;
            if (links.Count >= maxLinks) return;
            // A base element decides where relative links go.
            if (baseUri != null && !HasScheme(target) && Uri.TryCreate(baseUri, target, out Uri? resolved)) target = resolved.OriginalString.Length > 0 ? resolved.AbsoluteUri : target;
            links.Add(new EmailHtmlLink(target, element.LocalName == "area" ? element.GetAttribute("alt") ?? string.Empty : ReadText(element)));
        }
    }

    // The report names the document first, which adds nothing for a message body.
    private static string? TrimDocument(string? location) =>
        location != null && location.StartsWith("HTML/", StringComparison.Ordinal) ? location.Substring(5) : location;

    private static bool HasScheme(string target) {
        int colon = target.IndexOf(':');
        int delimiter = target.IndexOfAny(new[] { '/', '?', '#', '\\' });
        return colon > 0 && (delimiter < 0 || colon < delimiter);
    }

    // Bounded, because damaged markup can nest links and would otherwise be read once for each level.
    private static string ReadText(IElement link) {
        var text = new StringBuilder();
        var pending = new Stack<INode>();
        pending.Push(link);
        for (int visited = 0; pending.Count > 0 && visited < MaxLinkTextNodes && text.Length < MaxLinkTextCharacters; visited++) {
            INode node = pending.Pop();
            if (node is IText value) {
                text.Append(value.Data, 0, Math.Min(value.Data.Length, MaxLinkTextCharacters - text.Length));
                continue;
            }
            if (node is IElement { LocalName: "script" or "style" or "template" }) continue;
            if (node is IElement { LocalName: "img" } image) text.Append(' ').Append(image.GetAttribute("alt")).Append(' ');
            if (node is IElement { LocalName: "br" or "div" or "p" or "td" or "tr" or "table" or "li" }) text.Append(' ');
            int room = MaxLinkTextNodes - pending.Count;
            for (int index = Math.Min(node.ChildNodes.Length, Math.Max(0, room)) - 1; index >= 0; index--) pending.Push(node.ChildNodes[index]);
        }
        return string.Join(" ", text.ToString().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }
}
