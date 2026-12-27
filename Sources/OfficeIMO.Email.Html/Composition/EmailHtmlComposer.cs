using OfficeIMO.Drawing;
using OfficeIMO.Html.Dom;

namespace OfficeIMO.Email;

/// <summary>Settings for a reply or forward draft with an HTML body. Pictures and other resources are never quoted.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailHtmlCompositionOptions : EmailCompositionOptions {
    /// <summary>Maximum original body characters accepted before HTML/RTF projection.</summary>
    public int MaxSourceCharacters { get; set; } = 2 * 1024 * 1024;
    /// <summary>Maximum final HTML characters, including authored text, quotation, encoding and document markup.</summary>
    public int MaxProjectionCharacters { get; set; } = 16 * 1024 * 1024;
}

/// <summary>Quotes the original through the canonical untrusted HTML policy without loading resources.</summary>
internal static class EmailHtmlComposer {
    /// <summary>Creates a reply with safely encoded authored text and a bounded HTML quotation.</summary>
    public static EmailCompositionResult Reply(EmailDocument original, EmailAddress from, string text,
        EmailHtmlCompositionOptions? options = null) => Compose(original, from, text, 0, options);
    /// <summary>Creates a reply to all intended original recipients, with safe HTML quotation.</summary>
    public static EmailCompositionResult ReplyAll(EmailDocument original, EmailAddress from, string text,
        EmailHtmlCompositionOptions? options = null) => Compose(original, from, text, 1, options);
    /// <summary>Creates a forward draft with safe HTML quotation and no recipients. Set
    /// <see cref="EmailCompositionOptions.IncludeAttachments"/> on <see cref="EmailHtmlCompositionOptions"/> to take the original attachments along.</summary>
    public static EmailCompositionResult Forward(EmailDocument original, EmailAddress from, string text,
        EmailHtmlCompositionOptions? options = null) => Compose(original, from, text, 2, options);

    private static EmailCompositionResult Compose(EmailDocument original, EmailAddress from, string text,
        int mode, EmailHtmlCompositionOptions? options) {
        var effective = options ?? new EmailHtmlCompositionOptions();
        if (effective.MaxSourceCharacters <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxSourceCharacters must be positive.");
        if (effective.MaxProjectionCharacters <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxProjectionCharacters must be positive.");
        var corePolicy = new EmailCompositionOptions { QuoteOriginal = false, MaxQuoteCharacters = effective.MaxQuoteCharacters,
            MaxReferences = effective.MaxReferences, Date = effective.Date, IncludeAttachments = effective.IncludeAttachments,
            QuoteHeader = effective.QuoteHeader, Wording = effective.Wording };
        foreach (string address in effective.OwnAddresses) corePolicy.OwnAddresses.Add(address);
        var composition = mode == 0 ? EmailComposer.Reply(original, from, text, corePolicy)
            : mode == 1 ? EmailComposer.ReplyAll(original, from, text, corePolicy) : EmailComposer.Forward(original, from, text, corePolicy);
        var diagnostics = new List<EmailDiagnostic>(composition.Diagnostics);
        string html = TextHtml(text, effective.MaxProjectionCharacters);
        if (effective.QuoteOriginal && effective.MaxQuoteCharacters > 0) {
            // Prefer the rich source for both alternatives so they quote the same representation.
            var index = EmailIndexText.Create(original, new EmailIndexTextOptions {
                PreferPlainText = false, MaxSourceCharacters = effective.MaxSourceCharacters,
                MaxProjectionCharacters = effective.MaxProjectionCharacters, MaxTextCharacters = effective.MaxQuoteCharacters });
            diagnostics.AddRange(index.Diagnostics);
            if (index.SourceKind == EmailBodySourceKind.None) return Finish();
            if (index.WasTruncated || index.SourceKind == EmailBodySourceKind.PlainText) {
                AddQuote(TextHtml(index.FullText, effective.MaxProjectionCharacters));
                if (index.WasTruncated) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_TEXT_QUOTE_FALLBACK", "The rich quotation exceeded its bound; bounded text was quoted instead."));
                return Finish();
            }
            var htmlPolicy = HtmlLoadOptions.UntrustedDefaults;
            htmlPolicy.Limits.MaxInputCharacters = effective.MaxProjectionCharacters;
            var projection = EmailBodyProjection.Create(original, new EmailBodyProjectionOptions {
                IncludeResources = false, IncludeResourceReferences = false,
                MaxBodySourceCharacters = effective.MaxSourceCharacters, HtmlOptions = htmlPolicy });
            diagnostics.AddRange(projection.Diagnostics);
            var document = projection.Document.CreateDocumentForConversion();
            var body = document.Body;
            // Outlook conditional comments can carry hidden VML resources outside the URL policy's element tree.
            foreach (var comment in document.Descendants().Where(node => node.Kind == HtmlNodeKind.Comment).ToArray()) comment.Remove();
            foreach (var element in document.Descendants().OfType<HtmlElement>().ToArray()) {
                element.RemoveAttribute("style");
                string name = element.LocalName;
                if (name == "img" || name == "picture" || name == "source" || name == "audio" || name == "video" ||
                    name == "object" || name == "embed" || name == "iframe" || name == "svg" || name == "style" || name == "link" ||
                    name == "input" || name == "button" || name == "select" || name == "textarea" || name == "meta") {
                    element.Remove();
                }
            }
            diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_RESOURCES_OMITTED",
                "The quotation leaves out resource references, pictures, other resource elements and form controls."));
            string quote = body?.InnerHtml ?? string.Empty;
            // The direction of a whole message is on an element that the quotation does not have.
            bool isRightToLeft = projection.IsRightToLeft;
            // Never clip markup mid-tag. A large rich quote becomes a scalar-safe text quotation.
            if (index.WasTruncated || quote.Length > effective.MaxQuoteCharacters) {
                quote = TextHtml(index.FullText, effective.MaxProjectionCharacters);
                isRightToLeft = false;
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_TEXT_QUOTE_FALLBACK", "The rich quotation exceeded its bound; bounded text was quoted instead."));
            }
            AddQuote(quote, isRightToLeft);

            void AddQuote(string quotation, bool isRightToLeft = false) {
                var introduction = EmailQuoteIntroduction.Create(original, forward: mode == 2, effective);
                string heading = introduction.ToHtml(OfficeHtmlText.Escape);
                string open = isRightToLeft ? "<blockquote dir=\"rtl\">" : "<blockquote>";
                EnsureProjectionLength((long)html.Length + heading.Length + open.Length + quotation.Length + "</blockquote>".Length, effective.MaxProjectionCharacters);
                html = string.Concat(html, heading, open, quotation) + "</blockquote>";
                composition.Document.Body.Text += EmailComposer.FormatQuote(introduction, index.FullText.TrimEnd('\n'));
            }
        }
        return Finish();

        EmailCompositionResult Finish() {
            const string prefix = "<!DOCTYPE html><html><head><meta charset=\"utf-8\"></head><body>";
            const string suffix = "</body></html>";
            EnsureProjectionLength((long)prefix.Length + html.Length + suffix.Length, effective.MaxProjectionCharacters);
            composition.Document.Body.Html = prefix + html + suffix;
            composition.Document.Body.HtmlCharset = "utf-8";
            return new EmailCompositionResult(composition.Document, diagnostics.AsReadOnly());
        }
    }
    private static string TextHtml(string text, int maximum) {
        ArgumentNullException.ThrowIfNull(text);
        EnsureProjectionLength(text.Length, maximum);
        string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
        // The browser finds the direction of each text from its first letter.
        var output = new System.Text.StringBuilder(OfficeTextElements.ContainsRightToLeft(text) ? "<div dir=\"auto\">" : "<div>");
        for (int offset = 0; offset < normalized.Length;) {
            int count = Math.Min(4096, normalized.Length - offset);
            if (offset + count < normalized.Length && char.IsHighSurrogate(normalized[offset + count - 1])) count--;
            string encoded = OfficeHtmlText.Escape(normalized.Substring(offset, count)).Replace("\n", "<br>");
            EnsureProjectionLength((long)output.Length + encoded.Length + "</div>".Length, maximum);
            output.Append(encoded);
            offset += count;
        }
        EnsureProjectionLength((long)output.Length + "</div>".Length, maximum);
        return output.Append("</div>").ToString();
    }

    private static void EnsureProjectionLength(long length, int maximum) {
        if (length > maximum) throw new OfficeLimitExceededException(OfficeLimitOwners.Email, "MaxProjectionCharacters", maximum, message: "The composed HTML exceeds MaxProjectionCharacters.");
    }
}
