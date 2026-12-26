using System.Globalization;
using AngleSharp.Html.Dom;
using OfficeIMO.ContentSafety;

namespace OfficeIMO.Email;

/// <summary>
/// Reads links and hidden text from an email HTML body for <see cref="EmailDocument.ExplainAsync"/>. Set it as
/// <see cref="EmailExplanationOptions.HtmlInspector"/>. It never loads a resource and does not change the body.
/// </summary>
public sealed class EmailHtmlInspector : IEmailHtmlInspector {
    private const int MaxHiddenTextFindings = 10000;
    private const int MaxLinkTextCharacters = 2000;
    private const int MaxLinkTextNodes = 1000;
    private const string TooComplex = "The HTML body is too complex or damaged to be checked completely.";

    /// <inheritdoc />
    public EmailHtmlInspection Inspect(string html, int maxLinks, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxLinks);
        cancellationToken.ThrowIfCancellationRequested();
        var links = new List<EmailHtmlLink>();
        var hiddenText = new List<EmailHtmlHiddenText>();
        var hiddenNodes = new HashSet<INode>();
        string? hiddenTextReason = null;
        string? linksReason = null;
        try {
            HtmlLoadOptions options = HtmlLoadOptions.UntrustedDefaults;
            options.IncludeNormalizedHtml = false;
            options.BodyContentsOnly = false;
            HtmlConversionDocument conversion = HtmlConversionDocument.Parse(html, options, cancellationToken);
            IHtmlDocument document = conversion.CreateSourceDocumentForConversion();
            // Hidden text comes first, because it is not part of what a link shows.
            hiddenTextReason = CollectHiddenText(document, conversion.Limits, html.Length, hiddenText, hiddenNodes, out bool stopped, cancellationToken);
            linksReason = CollectLinks(document, maxLinks, links, hiddenNodes, cancellationToken);
            // Link texts leave out what is hidden, which is not fully known when the search stopped.
            if (stopped) linksReason ??= "Link texts can include hidden text, because the search for hidden text stopped early.";
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or NotSupportedException) {
            hiddenTextReason ??= TooComplex;
            linksReason = TooComplex;
        }
        return new EmailHtmlInspection(links, hiddenText, linksReason, hiddenTextReason);
    }

    private static string? CollectHiddenText(IHtmlDocument document, HtmlConversionLimits limits, int characters,
        List<EmailHtmlHiddenText> hiddenText, HashSet<INode> hiddenNodes, out bool stopped, CancellationToken cancellationToken) {
        OfficeContentSafetyReport report;
        stopped = true;
        try {
            report = HtmlContentSafety.Inspect(document, new OfficeContentSafetyOptions {
                MaxCharacters = Math.Max(1, characters),
                MaxFindings = MaxHiddenTextFindings,
                IncludeNonPrimaryContent = false
            }, limits, hiddenNodes, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.LimitName == nameof(OfficeContentSafetyOptions.MaxFindings)) {
            return "The HTML body has more than " + MaxHiddenTextFindings.ToString("N0", CultureInfo.InvariantCulture) +
                " pieces of hidden text, too many to list.";
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or NotSupportedException) {
            return TooComplex;
        }
        stopped = false;
        foreach (OfficeContentSafetyFinding finding in report.Findings) {
            cancellationToken.ThrowIfCancellationRequested();
            if (finding.Kind == OfficeContentConcealmentKind.NonPrimaryContent) continue;
            var hidden = new EmailHtmlHiddenText(finding.Kind.ToString(), finding.TextPreview, finding.TextLength,
                TrimDocument(finding.Location), finding.IsInstructionLike);
            // Signals can also come from a wider context than this text. Then it alone does not explain them.
            if (finding.IsInstructionLike && finding.InspectedText is { } text) {
                var signals = new HashSet<string>(OfficeContentInstructionDetector.Detect(text), StringComparer.Ordinal);
                if (finding.InspectedReadText is { } readText) signals.UnionWith(OfficeContentInstructionDetector.Detect(readText));
                if (signals.SetEquals(finding.InstructionSignals)) {
                    hidden.FullText = text;
                    hidden.FullReadText = finding.InspectedReadText;
                }
            }
            hiddenText.Add(hidden);
        }
        return report.Diagnostics.Contains("CONTENT_INSTRUCTION_SCAN_INCOMPLETE")
            ? "Not all hidden text was checked for instructions to a program or an assistant." : null;
    }

    private static string? CollectLinks(IHtmlDocument document, int maxLinks, List<EmailHtmlLink> links, HashSet<INode> hiddenNodes,
        CancellationToken cancellationToken) {
        Uri? baseUri = ReadBase(document);
        bool shortened = false;
        foreach (IElement element in document.All) {
            if (element.LocalName is not ("a" or "area")) continue;
            cancellationToken.ThrowIfCancellationRequested();
            string? target = element.GetAttribute("href") ?? element.GetAttribute("xlink:href");
            if (target != null) target = EmailLinkTarget.RemoveIgnored(target);
            // An empty link or one to a place in the same document opens the base address when the document declares one.
            if (target == null || baseUri == null && (target.Length == 0 || target[0] == '#')) continue;
            if (links.Count >= maxLinks) break;
            // Browsers read "http:page" as a relative link when the base address has the same scheme.
            if (baseUri != null && target.StartsWith(baseUri.Scheme + ":", StringComparison.OrdinalIgnoreCase)) {
                // A space after the scheme is part of the path. Left as it is, it would be trimmed and could expose two slashes.
                string rest = target.Substring(baseUri.Scheme.Length + 1).Replace(" ", "%20");
                if (IsRelative(rest)) target = rest;
            }
            if (baseUri != null && IsRelative(target) && Uri.TryCreate(baseUri, target, out Uri? resolved)) target = resolved.AbsoluteUri;
            string text = IsHidden(element, hiddenNodes) ? string.Empty
                : element.LocalName == "area" ? element.GetAttribute("alt") ?? string.Empty
                : ReadText(element, hiddenNodes, ref shortened);
            links.Add(new EmailHtmlLink(target, text));
        }
        return shortened ? "Some link texts are too long to be checked completely." : null;
    }

    private static Uri? ReadBase(IHtmlDocument document) {
        string? value = document.QuerySelector("base[href]")?.GetAttribute("href");
        if (value == null) return null;
        value = EmailLinkTarget.RemoveIgnored(value);
        if (EmailLinkTarget.StartsWithHost(value)) value = "https:" + value.Replace('\\', '/');
        return Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) && (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps) ? uri : null;
    }

    // The report names the document first, which adds nothing for a message body.
    private static string? TrimDocument(string? location) =>
        location != null && location.StartsWith("HTML/", StringComparison.Ordinal) ? location.Substring(5) : location;

    private static bool IsRelative(string target) {
        if (EmailLinkTarget.StartsWithHost(target)) return false;
        int colon = target.IndexOf(':');
        int delimiter = target.IndexOfAny(new[] { '/', '?', '#', '\\' });
        return colon <= 0 || delimiter >= 0 && delimiter < colon;
    }

    private static bool IsHidden(IElement element, HashSet<INode> hiddenNodes) {
        if (hiddenNodes.Count == 0) return false;
        for (INode? node = element; node != null; node = node.Parent) {
            if (hiddenNodes.Contains(node)) return true;
        }
        return false;
    }

    // Bounded, because damaged markup can nest links and would otherwise be read once for each level.
    private static string ReadText(IElement link, HashSet<INode> hiddenNodes, ref bool shortened) {
        var text = new StringBuilder();
        // An empty entry marks the end of a block, where a mail program starts a new line.
        var pending = new Stack<INode?>();
        pending.Push(link);
        int visited = 0;
        while (pending.Count > 0) {
            if (++visited > MaxLinkTextNodes) {
                shortened = true;
                break;
            }
            INode? node = pending.Pop();
            if (node == null) {
                Append(text, " ");
                continue;
            }
            if (hiddenNodes.Contains(node)) continue;
            if (node is IText value) {
                if (!Append(text, value.Data)) shortened = true;
                continue;
            }
            if (node is IElement { LocalName: "script" or "style" or "template" }) continue;
            if (node is IElement { LocalName: "img" } image && !Append(text, " " + image.GetAttribute("alt") + " ")) shortened = true;
            if (node is IElement { LocalName: "br" or "div" or "p" or "td" or "th" or "tr" or "table" or "li" or "ul" or "ol" or "center" or "blockquote" or "pre"
                or "section" or "article" or "header" or "footer" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" }) {
                Append(text, " ");
                pending.Push(null);
            }
            int count = Math.Min(node.ChildNodes.Length, Math.Max(0, MaxLinkTextNodes - pending.Count));
            if (count < node.ChildNodes.Length) shortened = true;
            for (int index = count - 1; index >= 0; index--) pending.Push(node.ChildNodes[index]);
        }
        return text.ToString().Trim();
    }

    /// <summary>Appends with white space collapsed, so that it cannot use up the limit. Returns false when text was left out.</summary>
    private static bool Append(StringBuilder text, string value) {
        foreach (char character in value) {
            if (char.IsWhiteSpace(character)) {
                if (text.Length > 0 && text[text.Length - 1] != ' ' && text.Length < MaxLinkTextCharacters) text.Append(' ');
            } else if (text.Length >= MaxLinkTextCharacters) {
                return false;
            } else {
                text.Append(character);
            }
        }
        return true;
    }
}
