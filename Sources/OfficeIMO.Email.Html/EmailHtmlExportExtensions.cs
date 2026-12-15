using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Writes safe local HTML copies of email messages, saving embedded images without downloading remote resources.</summary>
/// <remarks>Copies retain the body, sender, date, and To and Cc recipients; HTML sanitization does not anonymize message content.
/// Body and resource findings arrive as report diagnostics.</remarks>
public static class EmailHtmlExportExtensions {
    private static readonly UTF8Encoding Utf8NoBom = new(false);

    /// <summary>Converts the message to sanitized, self-contained HTML.</summary>
    /// <remarks>Embedded body resources, such as <c>cid:</c> images, become <c>data:</c> URIs read within the projection budgets.
    /// Regular attachments are not included. The report arrives through <see cref="OfficeOutputOptions.OnReport"/>.</remarks>
    public static string ToHtml(this EmailDocument document, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts the message to self-contained HTML, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this EmailDocument document, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailHtmlExportOptions effective = EmailHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report),
            cancellationToken);
    }

    /// <summary>Writes the message as self-contained HTML to a caller-owned stream, which stays open.</summary>
    /// <remarks>Embedded body resources become <c>data:</c> URIs. A stream that can seek holds only this HTML afterwards and is rewound.
    /// A stream has no folder for attachment files, so <see cref="EmailHtmlExportOptions.IncludeAttachments"/> must stay off.</remarks>
    public static OfficeConversionReport SaveAsHtml(this EmailDocument document, Stream stream, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailHtmlExportOptions effective = CreateStreamOptions(options);
        string html = document.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(html), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the message as self-contained HTML to a caller-owned stream, which stays open.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this EmailDocument document, Stream stream,
        EmailHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailHtmlExportOptions effective = CreateStreamOptions(options);
        var (bytes, report) = await Task.Run(() => {
            string html = document.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(html), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes sanitized HTML and its embedded resources next to it, and returns the report with the resource folder.</summary>
    /// <remarks>Every save writes its resources to a fresh folder, so the HTML can be replaced atomically without changing an
    /// earlier copy's resources. Resource files written before a later failure remain.</remarks>
    public static EmailHtmlExportReport SaveAsHtml(this EmailDocument document, string path, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailHtmlExportOptions effective = EmailHtmlExportOptions.CreateEffective(options);
        return SaveToPath(document, path, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes sanitized HTML and its embedded resources next to it.</summary>
    /// <remarks>Conversion and resource extraction run on the thread pool so the caller is not blocked.</remarks>
    public static Task<EmailHtmlExportReport> SaveAsHtmlAsync(this EmailDocument document, string path,
        EmailHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailHtmlExportOptions effective = EmailHtmlExportOptions.CreateEffective(options);
        return Task.Run(() => SaveToPath(document, path, effective, cancellationToken), cancellationToken);
    }

    /// <summary>Writes a message read from a store or message file as HTML, with an operation-scoped full read.</summary>
    /// <inheritdoc cref="SaveAsHtml(EmailDocument, string, EmailHtmlExportOptions?, CancellationToken)" path="/remarks"/>
    public static EmailHtmlExportReport SaveAsHtml(this EmailMessage message, string path, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(message);
        return message.UseDocument(document => document.SaveAsHtml(path, options, cancellationToken), cancellationToken);
    }

    /// <summary>Converts a message read from a store or message file to self-contained HTML, with an operation-scoped full read.</summary>
    /// <remarks>The page does not keep the source open, so the source file can be changed or deleted afterwards.</remarks>
    public static string ToHtml(this EmailMessage message, EmailHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(message);
        return message.UseDocument(document => document.ToHtml(options, cancellationToken), cancellationToken);
    }

    private static EmailHtmlExportOptions CreateStreamOptions(EmailHtmlExportOptions? options) {
        EmailHtmlExportOptions effective = EmailHtmlExportOptions.CreateEffective(options);
        if (effective.IncludeAttachments) {
            throw new ArgumentException("A stream has no folder for attachment files. Save to a path to include attachments.",
                nameof(EmailHtmlExportOptions.IncludeAttachments));
        }
        return effective;
    }

    private static EmailHtmlExportReport SaveToPath(EmailDocument document, string path, EmailHtmlExportOptions options,
        CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        string output = System.IO.Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict), output);
        cancellationToken.ThrowIfCancellationRequested();
        EmailBodyProjectionResult projection = EmailBodyProjection.Create(document);
        var diagnostics = projection.Diagnostics.ToList();
        var selected = new HashSet<int>();
        foreach (EmailBodyResource resource in projection.Resources) {
            int index = document.Attachments.IndexOf(resource.SourceAttachment);
            if (index >= 0) selected.Add(index);
        }
        if (options.IncludeAttachments) for (int i = 0; i < document.Attachments.Count; i++) selected.Add(i);
        string? assets = null;
        EmailAttachmentExtractionResult? extraction = null;
        var paths = new Dictionary<int, string>();
        if (selected.Count > 0) {
            assets = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(output)!,
                System.IO.Path.GetFileNameWithoutExtension(output) + ".assets-" + Guid.NewGuid().ToString("N"));
            extraction = EmailAttachmentExtractor.Extract(document, assets,
                new EmailAttachmentExtractionOptions(includeHidden: true, selectedAttachmentIndexes: selected), cancellationToken);
            diagnostics.AddRange(extraction.Diagnostics);
            foreach (EmailAttachmentExtractionEntry entry in extraction.Entries) {
                diagnostics.AddRange(entry.Diagnostics);
                if (entry.OutputPath != null) paths.Add(int.Parse(entry.SourcePath, System.Globalization.CultureInfo.InvariantCulture),
                    Uri.EscapeDataString(System.IO.Path.GetFileName(assets)) + "/" +
                    Uri.EscapeDataString(System.IO.Path.GetFileName(entry.OutputPath)));
            }
            if (extraction.Truncated || extraction.Entries.Any(e => e.OutputPath == null))
                throw new InvalidDataException("HTML resources could not all be exported. Earlier resource files remain; inspect the source's content availability and extraction limits.");
        }
        string body = CreateSafeBody(projection, diagnostics, _ => {
            paths.TryGetValue(document.Attachments.IndexOf(_.SourceAttachment), out string? local);
            return local;
        }, cancellationToken);
        var links = new StringBuilder();
        if (options.IncludeAttachments) foreach (KeyValuePair<int, string> item in paths.OrderBy(p => p.Key)) {
            if (document.Attachments[item.Key].IsInline) continue;
            links.Append("<li><a href=\"").Append(WebUtility.HtmlEncode(item.Value)).Append("\">")
                .Append(WebUtility.HtmlEncode(document.Attachments[item.Key].FileName ?? "attachment")).Append("</a></li>");
        }
        byte[] bytes = Utf8NoBom.GetBytes(CreatePage(document, body, links.ToString()));
        var findings = new EmailHtmlExportReport(null, assets, extraction, timer.Elapsed, MapDiagnostics(diagnostics));
        if (options.LossPolicy == OfficeLossPolicy.Fail) findings.ThrowIfLoss();
        OfficeConversionFailures.Run(findings, () => {
            OfficeOutputBytes.Check(bytes, options);
            OfficeFileCommit.WriteAtomically(output, stream => stream.Write(bytes, 0, bytes.Length), cancellationToken, conflict);
        });
        return new EmailHtmlExportReport(output, assets, extraction, timer.Elapsed, findings.Diagnostics);
    }

    // Converts to self-contained HTML and returns the completed report.
    internal static string ToHtml(this EmailDocument document, EmailHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        EmailHtmlExportOptions effective = EmailHtmlExportOptions.CreateEffective(options);
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailBodyProjectionResult projection = EmailBodyProjection.Create(document);
        var diagnostics = projection.Diagnostics.ToList();
        HtmlConversionLimits limits = projection.Document.Limits;
        var dataUrls = new Dictionary<EmailBodyResource, string>();
        string body = CreateSafeBody(projection, diagnostics, _ => {
            if (!dataUrls.TryGetValue(_, out string? url)) {
                string prefix = "data:" + DataUrlMediaType(_.ContentType) + ";base64,";
                byte[] content = _.ReadAllBytes(cancellationToken);
                long characters = prefix.Length + 4L * ((content.LongLength + 2L) / 3L);
                // Declared lengths remain read-budget metadata. Actual decoded
                // bytes decide whether an encoded value fits the shared boundary.
                HtmlConversionSourceWriter.ValidateLength(characters, limits);
                url = prefix + Convert.ToBase64String(content);
                dataUrls.Add(_, url);
            }
            return url;
        }, cancellationToken);
        string html = CreatePage(document, body, string.Empty, limits, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        var source = new EmailHtmlExportReport(null, null, null, timer.Elapsed, MapDiagnostics(diagnostics));
        return OfficeConversionOutput.CompleteText(html, source, effective, null, out report);
    }

    // Warnings and errors describe content the copy could not keep as it was; information does not.
    private static IEnumerable<OfficeDiagnostic> MapDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) =>
        diagnostics.Select(diagnostic => new OfficeDiagnostic(
            diagnostic.Code,
            diagnostic.Severity switch {
                EmailDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                EmailDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            },
            diagnostic.Message,
            diagnostic.Location,
            "Email",
            diagnostic.Severity == EmailDiagnosticSeverity.Information ? OfficeConversionLossKind.None
                : diagnostic.Code == "EMAIL_BODY_RTF_PROJECTED" ? OfficeConversionLossKind.Approximation
                : OfficeConversionLossKind.Omission));

    private static string CreateSafeBody(EmailBodyProjectionResult projection, List<EmailDiagnostic> diagnostics,
        Func<EmailBodyResource, string?> resourceUrl, CancellationToken cancellationToken) {
        HtmlUrlPolicy resources = HtmlUrlPolicy.CreateOfficeIMOProfile();
        resources.ResolvedUrlTransform = reference => {
            EmailBodyResource? resource = projection.ResolveResource(reference);
            string? url = resource == null ? null : resourceUrl(resource);
            if (url != null) return url;
            if (reference.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return reference;
            diagnostics.Add(new EmailDiagnostic("EMAIL_HTML_RESOURCE_UNRESOLVED",
                "A resource reference has no saved local resource.", EmailDiagnosticSeverity.Warning, reference));
            return null;
        };
        var htmlOptions = HtmlConversionDocumentOptions.UntrustedDefaults;
        htmlOptions.ResourceUrlPolicy = resources;
        HtmlConversionDocument html = HtmlConversionDocument.Parse(projection.Html, htmlOptions, cancellationToken);
        return EmailBodyProjection.CreateSafeEmailHtml(html);
    }

    private static string CreatePage(EmailDocument document, string body, string attachmentLinks,
        HtmlConversionLimits? limits = null, CancellationToken cancellationToken = default) {
        string subject = WebUtility.HtmlEncode(document.Subject ?? "Message");
        var header = new StringBuilder();
        AppendHeaderField(header, "From", document.From?.ToString());
        AppendHeaderField(header, "Date", document.Date?.ToString("dddd, d MMMM yyyy HH:mm zzz", System.Globalization.CultureInfo.InvariantCulture));
        AppendHeaderField(header, "To", FormatRecipients(document, EmailRecipientKind.To));
        AppendHeaderField(header, "Cc", FormatRecipients(document, EmailRecipientKind.Cc));
        using var content = new HtmlConversionSourceWriter.BoundedWriter(
            limits ?? new HtmlConversionLimits(), cancellationToken);
        content.Append("<!doctype html><html><head><meta charset=\"utf-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src 'self' data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\"><title>")
            .Append(subject).Append("</title></head><body><header><h1>").Append(subject)
            .Append("</h1><p>").Append(header.ToString()).Append("</p></header><hr>").Append(body);
        if (attachmentLinks.Length > 0)
            content.Append("<hr><h2>Attachments</h2><ul>").Append(attachmentLinks).Append("</ul>");
        return content.Append("</body></html>").ToString();
    }

    private static void AppendHeaderField(StringBuilder header, string name, string? value) {
        if (string.IsNullOrWhiteSpace(value)) return;
        if (header.Length > 0) header.Append("<br>");
        header.Append(name).Append(": ").Append(WebUtility.HtmlEncode(value));
    }

    private static string FormatRecipients(EmailDocument document, EmailRecipientKind kind) =>
        string.Join(", ", document.Recipients.Where(_ => _.Kind == kind).Select(_ => _.Address?.ToString()).Where(_ => !string.IsNullOrEmpty(_)));

    private static string DataUrlMediaType(string contentType) {
        int parameters = contentType.IndexOf(';');
        string value = (parameters >= 0 ? contentType.Substring(0, parameters) : contentType).Trim().ToLowerInvariant();
        int slash = value.IndexOf('/');
        if (slash <= 0 || slash == value.Length - 1 || value.IndexOf('/', slash + 1) >= 0) return "application/octet-stream";
        foreach (char c in value) {
            if (c != '/' && !(c >= 'a' && c <= 'z') && !(c >= '0' && c <= '9') && "!#$&^_.+-".IndexOf(c) < 0) return "application/octet-stream";
        }
        return value;
    }
}
