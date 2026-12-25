using OfficeIMO.Html.Pdf;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Html;
using OfficeIMO.Rtf;
using System.Globalization;
using System.Net;

namespace OfficeIMO.Email;

/// <summary>Thin email image-export bridge over the HTML renderer.</summary>
public static partial class EmailImageExportExtensions {
    private static readonly Uri FallbackBaseUri =
        new Uri("https://officeimo.invalid/message/");

    // Renders the page PageSelector picks, or the first page when it is null. Options are the validated snapshot of one call.
    private static OfficeImageExportResult RenderImage(
        EmailDocument source,
        EmailImageExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.PageSelector != null) {
            var results = new List<OfficeImageExportResult>(1);
            RenderImages(source, results.Add, options, cancellationToken);
            return RequireSingle(results);
        }
        EmailRenderPreparation preparation = Prepare(source, options);
        OfficeImageExportResult result = preparation.Document.RenderImage(
            options.Format,
            preparation.Options,
            cancellationToken);
        return AttachDiagnostics(result, preparation.Diagnostics);
    }

    private static async Task<OfficeImageExportResult> RenderImageAsync(
        EmailDocument source,
        EmailImageExportOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.PageSelector != null) {
            var results = new List<OfficeImageExportResult>(1);
            await RenderImagesAsync(source, (result, _) => {
                results.Add(result);
                return Task.CompletedTask;
            }, options, cancellationToken).ConfigureAwait(false);
            return RequireSingle(results);
        }
        EmailRenderPreparation preparation = Prepare(source, options);
        OfficeImageExportResult rendered = await preparation.Document.RenderImageAsync(
            options.Format,
            preparation.Options,
            cancellationToken).ConfigureAwait(false);
        return AttachDiagnostics(rendered, preparation.Diagnostics);
    }

    private static OfficeImageExportResult RequireSingle(List<OfficeImageExportResult> results) {
        if (results.Count != 1) {
            throw new ArgumentException("PageSelector selects " + results.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " pages, but a single image needs exactly one. Use ToImages or SaveAsImages for several pages.",
                nameof(EmailImageExportOptions.PageSelector));
        }
        return results[0];
    }

    // Streams the pages PageSelector picks. The message renders once; its pages share one layout.
    private static void RenderImages(
        EmailDocument source,
        OfficeImageExportConsumer consumer,
        EmailImageExportOptions options,
        CancellationToken cancellationToken) {
        EmailRenderPreparation preparation = Prepare(source, options);
        preparation.Document.RenderImages(
            options.Format,
            result => consumer(AttachDiagnostics(result, preparation.Diagnostics)),
            preparation.Options,
            cancellationToken);
    }

    private static Task RenderImagesAsync(
        EmailDocument source,
        OfficeImageExportAsyncConsumer consumer,
        EmailImageExportOptions options,
        CancellationToken cancellationToken) {
        EmailRenderPreparation preparation = Prepare(source, options);
        return preparation.Document.RenderImagesAsync(
            options.Format,
            (result, token) => consumer(AttachDiagnostics(result, preparation.Diagnostics), token),
            preparation.Options,
            cancellationToken);
    }

    private static EmailRenderPreparation Prepare(
        EmailDocument source,
        EmailImageExportOptions options) {
        ArgumentNullException.ThrowIfNull(source);
        // The renderer works on its own copy. Loss policy and progress apply once, to the
        // results with the email body diagnostics attached, so the inner render must not apply them first.
        EmailImageExportOptions renderOptions = options.Clone();
        renderOptions.LossPolicy = OfficeLossPolicy.Report;
        renderOptions.Progress = null;
        renderOptions.Culture = null;
        EmailMessageHtml message = PrepareMessage(source, new EmailMessageLayout(
            options.IncludeMessageHeaders, IncludeAttachmentList: false, Print: false, options.PreferHtmlBody,
            options.IncludeInlineResources, options.Culture), renderOptions);
        return new EmailRenderPreparation(
            message.Document,
            renderOptions,
            message.Diagnostics.Select(MapBodyDiagnostic).ToList().AsReadOnly());
    }

    // Shared by image and PDF output: one body projection, header block and inline-resource policy.
    // The render options are configured in place with the inline resolvers and effective base URI.
    private static EmailMessageHtml PrepareMessage(EmailDocument source, EmailMessageLayout layout, HtmlRenderOptions render) {
        ArgumentNullException.ThrowIfNull(source);
        EmailBodyProjectionResult bodyProjection = EmailBodyProjection.Create(source,
            new EmailBodyProjectionOptions {
                IncludeResources = layout.IncludeInlineResources,
                SelectionPolicy = layout.PreferHtmlBody
                    ? EmailBodySelectionPolicy.Richest
                    : EmailBodySelectionPolicy.RtfFirst,
                // Network references stay only for a caller-supplied resolver; inline resources share the renderer's limits.
                RemoteResourcePolicy = render.ResourceResolver != null
                    ? EmailRemoteResourcePolicy.AllowByConsumerResolver
                    : EmailRemoteResourcePolicy.Block,
                MaxResourceBytes = render.MaxResourceBytes,
                MaxResourceCount = render.MaxResourceCount,
                MaxTotalResourceBytes = render.MaxTotalResourceBytes,
                BaseUri = render.BaseUri
            });
        string body = ExtractHtmlBody(bodyProjection.Html);
        string html = CreateDocumentHtml(source, body, layout, render.DefaultFontFamily);
        render.BaseUri ??= bodyProjection.Document.BaseUri ?? FallbackBaseUri;
        if (layout.IncludeInlineResources) ConfigureInlineResources(bodyProjection, render);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            html,
            new HtmlLoadOptions {
                BaseUri = render.BaseUri,
                UrlPolicy = render.UrlPolicy.Clone(),
                ResourceUrlPolicy = render.GetResourceUrlPolicy().Clone(),
                BodyContentsOnly = false
            });
        return new EmailMessageHtml(document, bodyProjection.Diagnostics);
    }

    private static string CreateDocumentHtml(
        EmailDocument source,
        string body,
        EmailMessageLayout layout,
        string fontFamily) {
        var builder = new StringBuilder();
        builder.Append("<!doctype html><html><head><meta charset=\"utf-8\"><style>")
            .Append(layout.Print ? "html{background:#fff}body{margin:0;padding:0;color:#172033;font-family:\""
                : "html{background:#f4f6f8}body{margin:0;padding:24px;color:#172033;font-family:\"")
            .Append(EscapeCssString(fontFamily))
            .Append("\",sans-serif}")
            .Append(layout.Print ? ".officeimo-email{margin:0}"
                : ".officeimo-email{max-width:920px;margin:0 auto;background:#fff;border:1px solid #d8dee8;border-radius:10px;padding:28px}")
            .Append(".officeimo-email-header{border-bottom:1px solid #e5e9f0;margin-bottom:24px;padding-bottom:18px}")
            .Append(".officeimo-email-subject{font-size:24px;font-weight:700;margin:0 0 16px}")
            .Append(".officeimo-email-field{display:grid;grid-template-columns:72px 1fr;gap:8px;margin:5px 0;font-size:13px}")
            .Append(".officeimo-email-label{color:#667085;font-weight:600}")
            .Append(".officeimo-email-body{font-size:16px;line-height:1.45;overflow-wrap:anywhere}")
            .Append(".officeimo-email-plain{white-space:pre-wrap;font:inherit;margin:0}")
            .Append(".officeimo-email-empty{color:#667085;font-style:italic}")
            .Append(".officeimo-email-attachments{border-top:1px solid #e5e9f0;margin-top:24px;padding-top:12px;font-size:13px}")
            .Append(".officeimo-email-attachments h2{font-size:14px;font-weight:700;margin:0 0 8px}")
            .Append(".officeimo-email-attachments ul{margin:0;padding-left:20px}")
            .Append(".officeimo-email-attachments li{margin:0 0 .25em}")
            .Append(".officeimo-email-attachment-meta{color:#667085}")
            .Append("img{max-width:100%;height:auto}table{max-width:100%}")
            .Append("</style></head><body><main class=\"officeimo-email\">");
        if (layout.IncludeMessageHeaders) AppendHeaders(builder, source, layout.Culture);
        builder.Append("<section class=\"officeimo-email-body\">")
            .Append(body)
            .Append("</section>");
        if (layout.IncludeAttachmentList) AppendAttachments(builder, source, layout.Culture ?? CultureInfo.InvariantCulture);
        builder.Append("</main></body></html>");
        return builder.ToString();
    }

    // Lists file attachments; hidden parts, contact photos and inline body resources are not separate attachments.
    private static void AppendAttachments(StringBuilder builder, EmailDocument source, CultureInfo culture) {
        EmailAttachment[] attachments = source.Attachments.Where(attachment => !attachment.IsHidden && !attachment.IsContactPhoto
            && !((attachment.IsInline || attachment.IsMimeRelated) && (!string.IsNullOrEmpty(attachment.ContentId)
                || !string.IsNullOrEmpty(attachment.ContentLocation)))).ToArray();
        if (attachments.Length == 0) return;
        builder.Append("<section class=\"officeimo-email-attachments\"><h2>Attachments (")
            .Append(attachments.Length.ToString(culture))
            .Append(")</h2><ul>");
        foreach (EmailAttachment attachment in attachments) {
            string name = attachment.FileName is { Length: > 0 } fileName ? fileName
                : attachment.EmbeddedDocument?.Subject is { Length: > 0 } subject ? subject : "(unnamed attachment)";
            builder.Append("<li>").Append(WebUtility.HtmlEncode(name));
            var meta = new List<string>(2);
            if (!string.IsNullOrWhiteSpace(attachment.ContentType)) meta.Add(attachment.ContentType!);
            long length = attachment.Length > 0 ? attachment.Length : attachment.Content?.LongLength ?? 0;
            if (length > 0) meta.Add(FormatSize(length, culture));
            if (meta.Count > 0)
                builder.Append(" <span class=\"officeimo-email-attachment-meta\">(")
                    .Append(WebUtility.HtmlEncode(string.Join(", ", meta))).Append(")</span>");
            builder.Append("</li>");
        }
        builder.Append("</ul></section>");
    }

    private static string FormatSize(long bytes, CultureInfo culture) {
        if (bytes < 1024) return bytes.ToString(culture) + " B";
        if (bytes < 1024 * 1024) return (bytes / 1024d).ToString("0.#", culture) + " KB";
        return (bytes / (1024d * 1024d)).ToString("0.#", culture) + " MB";
    }

    private static string EscapeCssString(string value) {
        var escaped = new StringBuilder(value.Length);
        foreach (char character in value) {
            switch (character) {
                case '\\': escaped.Append("\\\\"); break;
                case '"': escaped.Append("\\\""); break;
                case '\n': escaped.Append("\\A "); break;
                case '\r': escaped.Append("\\D "); break;
                case '\f': escaped.Append("\\C "); break;
                case '<': escaped.Append("\\3C "); break;
                case '>': escaped.Append("\\3E "); break;
                default:
                    if (character == '\0' || character < ' ' || character == '\u007F') {
                        escaped.Append('\\')
                            .Append(((int)character).ToString("X", System.Globalization.CultureInfo.InvariantCulture))
                            .Append(' ');
                    } else {
                        escaped.Append(character);
                    }
                    break;
            }
        }
        return escaped.ToString();
    }

    private static void AppendHeaders(StringBuilder builder, EmailDocument source, CultureInfo? culture) {
        builder.Append("<header class=\"officeimo-email-header\"><h1 class=\"officeimo-email-subject\">")
            .Append(WebUtility.HtmlEncode(
                string.IsNullOrWhiteSpace(source.Subject)
                    ? "(no subject)"
                    : source.Subject))
            .Append("</h1>");
        AppendField(builder, "From", source.From?.ToString());
        AppendField(builder, "To", JoinRecipients(source, EmailRecipientKind.To));
        AppendField(builder, "Cc", JoinRecipients(source, EmailRecipientKind.Cc));
        AppendField(builder, "Date", source.Date is { } date ? FormatDate(date, culture) : null);
        builder.Append("</header>");
    }

    private static string FormatDate(DateTimeOffset date, CultureInfo? culture) {
        if (Internal.OfficeDateText.CultureFor(date.DateTime, culture) is not { } supported)
            return date.ToString("u", CultureInfo.InvariantCulture);
        return date.ToString(supported.DateTimeFormat.ShortDatePattern + " " + supported.DateTimeFormat.ShortTimePattern + " zzz", supported);
    }

    private static void AppendField(
        StringBuilder builder,
        string label,
        string? value) {
        if (string.IsNullOrWhiteSpace(value)) return;
        builder.Append("<div class=\"officeimo-email-field\"><span class=\"officeimo-email-label\">")
            .Append(WebUtility.HtmlEncode(label))
            .Append("</span><span>")
            .Append(WebUtility.HtmlEncode(value))
            .Append("</span></div>");
    }

    private static string? JoinRecipients(
        EmailDocument source,
        EmailRecipientKind kind) {
        string[] recipients = source.Recipients
            .Where(recipient => recipient.Kind == kind)
            .Select(recipient => recipient.Address.ToString())
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .ToArray();
        return recipients.Length == 0 ? null : string.Join(", ", recipients);
    }

    private static string ExtractHtmlBody(string html) {
        IHtmlDocument document = HtmlConversionDocument.ParseSourceDocumentForAnalysis(html);
        string styles = string.Concat(
            document.Head?.QuerySelectorAll("style")
                .Select(element => element.OuterHtml) ??
            Enumerable.Empty<string>());
        return styles + (document.Body?.InnerHtml ??
                         document.DocumentElement?.InnerHtml ??
                         html);
    }

    private static void ConfigureInlineResources(
        EmailBodyProjectionResult projection,
        HtmlRenderOptions options) {
        HtmlUrlPolicy fallbackResourceUrlPolicy =
            (options.ResourceUrlPolicy ?? options.UrlPolicy).Clone();
        HtmlUrlPolicy resourcePolicy = fallbackResourceUrlPolicy.Clone();
        if (resourcePolicy.RestrictUrlSchemes) {
            resourcePolicy.AllowedUrlSchemes.Add("cid");
            resourcePolicy.AllowedUrlSchemes.Add(
                (options.BaseUri ?? FallbackBaseUri).Scheme);
        }
        resourcePolicy.DisallowFileUrls = false;
        options.ResourceUrlPolicy = resourcePolicy;
        HtmlRenderSynchronousResourceResolver? synchronousFallback =
            options.SynchronousResourceResolver;
        options.SynchronousResourceResolver = (
            HtmlRenderResourceRequest request,
            CancellationToken cancellationToken,
            out HtmlResolvedResource? resource) => {
            cancellationToken.ThrowIfCancellationRequested();
            EmailBodyResource? attachment = projection.ResolveResource(request.Source, request.Uri);
            if (attachment != null) {
                byte[] bytes;
                try {
                    bytes = attachment.ReadAllBytes(cancellationToken);
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
                    throw MapResourceLimit(exception);
                }
                resource = bytes.Length > 0
                    ? new HtmlResolvedResource(
                        bytes,
                        attachment.ContentType)
                    : null;
                return true;
            }
            if (request.Uri.Scheme.Equals(
                    "cid",
                    StringComparison.OrdinalIgnoreCase)) {
                resource = null;
                return true;
            }
            if (synchronousFallback != null &&
                HtmlUrlPolicyEvaluator.IsAllowed(
                    request.Uri.AbsoluteUri,
                    fallbackResourceUrlPolicy) &&
                synchronousFallback(
                    request,
                    cancellationToken,
                    out resource)) {
                return true;
            }
            resource = null;
            return false;
        };
        HtmlRenderResourceResolver? fallback = options.ResourceResolver;
        options.ResourceResolver = async (request, cancellationToken) => {
            EmailBodyResource? attachment = projection.ResolveResource(request.Source, request.Uri);
            if (attachment != null) {
                byte[] bytes;
                try {
                    bytes = await attachment.ReadAllBytesAsync(cancellationToken).ConfigureAwait(false);
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
                    throw MapResourceLimit(exception);
                }
                if (bytes.Length > 0) {
                    return new HtmlResolvedResource(
                        bytes,
                        attachment.ContentType);
                }
                return null;
            }
            if (request.Uri.Scheme.Equals(
                    "cid",
                    StringComparison.OrdinalIgnoreCase)) {
                return null;
            }
            if (fallback == null ||
                !HtmlUrlPolicyEvaluator.IsAllowed(
                    request.Uri.AbsoluteUri,
                    fallbackResourceUrlPolicy)) {
                return null;
            }
            return await fallback(request, cancellationToken)
                .ConfigureAwait(false);
        };
    }

    private static Exception MapResourceLimit(OfficeLimitExceededException exception) =>
        string.Equals(
            exception.LimitName,
            "EmailBodyProjectionOptions.MaxTotalResourceBytes",
            StringComparison.Ordinal)
            ? new HtmlRenderTotalResourceByteLimitException(exception.Actual ?? 0L)
            : new HtmlRenderResourceByteLimitException(exception.Actual ?? 0L);

    private static OfficeDiagnostic MapBodyDiagnostic(EmailDiagnostic diagnostic) {
        string code;
        switch (diagnostic.Code) {
            case "EMAIL_BODY_RTF_PROJECTED":
                code = "EMAIL_IMAGE_RTF_BODY_PROJECTED";
                break;
            case "EMAIL_BODY_RTF_UNREADABLE":
                code = "EMAIL_IMAGE_RTF_BODY_UNREADABLE";
                break;
            case "EMAIL_BODY_MISSING":
                code = "EMAIL_IMAGE_BODY_MISSING";
                break;
            default:
                code = diagnostic.Code;
                break;
        }
        return OfficeImageExportDiagnostics.Create(
            diagnostic.Severity == OfficeDiagnosticSeverity.Error
                ? OfficeDiagnosticSeverity.Error
                : OfficeDiagnosticSeverity.Warning,
            code,
            diagnostic.Message,
            "Email body",
            diagnostic.Code == "EMAIL_BODY_RTF_PROJECTED"
                ? OfficeConversionLossKind.Approximation
                : OfficeConversionLossKind.Omission);
    }

    private static OfficeImageExportResult AttachDiagnostics(
        OfficeImageExportResult result,
        IReadOnlyList<OfficeDiagnostic> diagnostics) {
        if (diagnostics.Count == 0) return result;
        var combined = new List<OfficeDiagnostic>(
            diagnostics.Count + result.Diagnostics.Count);
        combined.AddRange(diagnostics);
        combined.AddRange(result.Diagnostics);
        return result.WithDiagnostics(combined);
    }

    private sealed class EmailMessageLayout(bool IncludeMessageHeaders, bool IncludeAttachmentList, bool Print,
        bool PreferHtmlBody, bool IncludeInlineResources, CultureInfo? Culture) {
        internal bool IncludeMessageHeaders { get; } = IncludeMessageHeaders;
        internal bool IncludeAttachmentList { get; } = IncludeAttachmentList;
        internal bool Print { get; } = Print;
        internal bool PreferHtmlBody { get; } = PreferHtmlBody;
        internal bool IncludeInlineResources { get; } = IncludeInlineResources;
        internal CultureInfo? Culture { get; } = Culture;
    }

    private sealed class EmailMessageHtml(HtmlConversionDocument document, IReadOnlyList<EmailDiagnostic> diagnostics) {
        internal HtmlConversionDocument Document { get; } = document;
        internal IReadOnlyList<EmailDiagnostic> Diagnostics { get; } = diagnostics;
    }

    private sealed class EmailRenderPreparation {
        internal EmailRenderPreparation(
            HtmlConversionDocument document,
            EmailImageExportOptions options,
            IReadOnlyList<OfficeDiagnostic> diagnostics) {
            Document = document;
            Options = options;
            Diagnostics = diagnostics;
        }

        internal HtmlConversionDocument Document { get; }
        internal EmailImageExportOptions Options { get; }
        internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
    }
}
