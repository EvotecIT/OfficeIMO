using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Email;

public static partial class EmailImageExportExtensions {
    /// <summary>Renders the message with its header block, body and attachment list to a PDF model.</summary>
    /// <remarks>The body uses the same selection, sanitization and inline-resource policy as image export. Body
    /// projection findings, such as an RTF-only body, are reported with the HTML-to-PDF findings.</remarks>
    public static PdfDocument ToPdf(this EmailDocument document, EmailPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Renders the message to a PDF model and returns the completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this EmailDocument document, EmailPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            PdfDocument value = run.Message.Document.ToPdf(run.Render, out OfficeConversionReport rendered, cancellationToken);
            report = run.Complete(rendered);
            return value;
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    /// <summary>Renders the message to a PDF model asynchronously, returning the model and report together.</summary>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this EmailDocument document,
        EmailPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            OfficeConversionResult<PdfDocument> rendered = await run.Message.Document.ToPdfAsync(run.Render, cancellationToken).ConfigureAwait(false);
            return new OfficeConversionResult<PdfDocument>(rendered.Value, run.Complete(rendered.Report));
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    /// <summary>Renders the message to a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this EmailDocument document, string path,
        EmailPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            return run.Complete(run.Message.Document.SaveAsPdf(path, run.Render, cancellationToken));
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    /// <summary>Renders the message to a caller-owned PDF stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this EmailDocument document, Stream stream,
        EmailPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            return run.Complete(run.Message.Document.SaveAsPdf(stream, run.Render, cancellationToken));
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    /// <summary>Asynchronously renders the message to a PDF file and returns the complete conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this EmailDocument document, string path,
        EmailPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            return run.Complete(await run.Message.Document.SaveAsPdfAsync(path, run.Render, cancellationToken).ConfigureAwait(false));
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    /// <summary>Asynchronously renders the message to a caller-owned PDF stream and returns the complete conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this EmailDocument document, Stream stream,
        EmailPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailPdfRun run = PreparePdf(document, options, cancellationToken);
        try {
            return run.Complete(await run.Message.Document.SaveAsPdfAsync(stream, run.Render, cancellationToken).ConfigureAwait(false));
        } catch (OfficeConversionException error) when (error.Report is { } failed) {
            throw run.Wrap(error, failed);
        }
    }

    // One snapshot per call: the body projection and the HTML-to-PDF rendering share the email options' shared settings.
    private static EmailPdfRun PreparePdf(EmailDocument document, EmailPdfExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailPdfExportOptions effective = EmailPdfExportOptions.CreateEffective(options);
        HtmlPdfExportOptions render = effective.HtmlPdfOptions;
        EmailMessageHtml message = PrepareMessage(document, new EmailMessageLayout(
            effective.IncludeMessageHeaders, effective.IncludeAttachmentList, Print: true, effective.PreferHtmlBody,
            effective.IncludeInlineResources, effective.Culture), render);
        OfficeDiagnostic[] bodyFindings = message.Diagnostics.Select(MapBodyPdfDiagnostic).ToArray();
        if (effective.LossPolicy == OfficeLossPolicy.Fail && bodyFindings.Any(finding => finding.LossKind != OfficeConversionLossKind.None)) {
            throw new OfficeConversionException("The email body projection reported fidelity loss.",
                new OfficeConversionReport("Email", "PDF", elapsed: timer.Elapsed, diagnostics: bodyFindings));
        }
        return new EmailPdfRun(message, render, bodyFindings, timer);
    }

    private sealed class EmailPdfRun {
        internal EmailPdfRun(EmailMessageHtml message, HtmlPdfExportOptions render, OfficeDiagnostic[] bodyFindings, Stopwatch timer) {
            Message = message;
            Render = render;
            BodyFindings = bodyFindings;
            Timer = timer;
        }

        internal EmailMessageHtml Message { get; }
        internal HtmlPdfExportOptions Render { get; }
        internal OfficeDiagnostic[] BodyFindings { get; }
        internal Stopwatch Timer { get; }

        internal OfficeConversionReport Complete(OfficeConversionReport rendered) =>
            new OfficeConversionReport("Email", rendered.Target, rendered.OutputPath, rendered.ItemsWritten, Timer.Elapsed,
                BodyFindings.Concat(rendered.Diagnostics));

        internal OfficeConversionException Wrap(OfficeConversionException error, OfficeConversionReport failed) =>
            new OfficeConversionException(error.Message, new OfficeConversionReport("Email", failed.Target, failed.OutputPath,
                failed.ItemsWritten, Timer.Elapsed, BodyFindings.Concat(failed.Diagnostics)), OfficeConversionFailures.Cause(error));
    }

    private static OfficeDiagnostic MapBodyPdfDiagnostic(EmailDiagnostic diagnostic) => new(
        diagnostic.Code,
        diagnostic.Severity == OfficeDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error : OfficeDiagnosticSeverity.Warning,
        diagnostic.Message,
        "Email body",
        "Email",
        diagnostic.Code == "EMAIL_BODY_RTF_PROJECTED" ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission);
}
