using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Adf;

/// <summary>Converts ADF through OfficeIMO's canonical Markdown and HTML models.</summary>
public static class AdfConverter {
    /// <summary>Converts an ADF document to the OfficeIMO Markdown object model.</summary>
    public static AdfConversionResult<MarkdownDocument> ToMarkdownDocument(
        AdfDocument document,
        AdfConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        return Complete(ProjectMarkdownDocument(document, effective), effective);
    }

    /// <summary>Converts an ADF document to Markdown text.</summary>
    public static AdfConversionResult<string> ToMarkdown(
        AdfDocument document,
        AdfConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        AdfConversionResult<string> result = ProjectMarkdown(document, effective);
        CheckOutputBytes(result.Value, effective);
        return Complete(result, effective);
    }

    /// <summary>Converts an ADF document to an HTML fragment through OfficeIMO.Markdown.</summary>
    /// <remarks>The report always includes a warning for the intermediate Markdown projection, even if no other fidelity issue is found, so <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion.</remarks>
    public static AdfConversionResult<string> ToHtml(
        AdfDocument document,
        MarkdownHtmlExportOptions? htmlOptions = null,
        AdfConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        AdfConversionResult<MarkdownDocument> result = ProjectMarkdownDocument(document, effective);
        var diagnostics = result.Report.NativeDiagnostics.ToList();
        diagnostics.Add(new AdfConversionDiagnostic(
            "ADF_TO_HTML_VIA_MARKDOWN",
            "$",
            "ADF is projected through the OfficeIMO Markdown model before HTML rendering.",
            AdfConversionSeverity.Warning));
        string html = result.Value.ToHtml(htmlOptions);
        AdfGraphGuard.Output(html, effective.Limits);
        CheckOutputBytes(html, effective);
        return Complete(new AdfConversionResult<string>(html, diagnostics), effective);
    }

    /// <summary>Converts Markdown text to ADF.</summary>
    public static AdfConversionResult<AdfDocument> FromMarkdown(string markdown, AdfConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(markdown);
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        AdfGraphGuard.Input(markdown, effective.Limits);
        // The parsed document only feeds the conversion, so nothing reads its source information.
        return Complete(ProjectAdf(MarkdownDocument.Parse(markdown, new MarkdownLoadOptions {
            MaxInputCharacters = Math.Max(1, markdown.Length), MaxNestingDepth = effective.Limits.MaxDepth, CaptureSyntaxTree = false
        }), effective), effective);
    }

    /// <summary>Converts an OfficeIMO Markdown document to ADF.</summary>
    public static AdfConversionResult<AdfDocument> FromMarkdown(MarkdownDocument markdown, AdfConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(markdown);
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        return Complete(ProjectAdf(markdown, effective), effective);
    }

    /// <summary>Converts HTML to ADF through OfficeIMO.Html and OfficeIMO.Markdown.Html.</summary>
    /// <remarks>The report includes any destination validation issues and always a warning for the intermediate Markdown projection, so <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion.</remarks>
    public static AdfConversionResult<AdfDocument> FromHtml(string html, HtmlMarkdownExportOptions? htmlOptions = null,
        AdfConversionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(html);
        AdfConversionOptions effective = AdfConversionOptions.CreateEffective(options, cancellationToken);
        AdfGraphGuard.Input(html, effective.Limits);
        MarkdownDocument markdown = HtmlConversionDocument.Parse(html).ToMarkdown(htmlOptions);
        AdfConversionResult<AdfDocument> result = ProjectAdf(markdown, effective);
        var diagnostics = result.Report.NativeDiagnostics.ToList();
        diagnostics.Insert(0, new AdfConversionDiagnostic(
            "ADF_HTML_VIA_MARKDOWN",
            "$",
            "HTML is projected through the OfficeIMO Markdown model before ADF generation.",
            AdfConversionSeverity.Warning));
        return Complete(new AdfConversionResult<AdfDocument>(result.Value, diagnostics), effective);
    }

    private static AdfConversionResult<string> ProjectMarkdown(AdfDocument document, AdfConversionOptions effective) {
        ArgumentNullException.ThrowIfNull(document);
        AdfGraphSafety.EnsureSafe(document, effective.Limits);
        var diagnostics = new List<AdfConversionDiagnostic>();
        string markdown = AdfToMarkdownConverter.Convert(document, effective, diagnostics);
        AdfGraphGuard.Output(markdown, effective.Limits);
        return new AdfConversionResult<string>(markdown, diagnostics);
    }

    private static AdfConversionResult<MarkdownDocument> ProjectMarkdownDocument(AdfDocument document, AdfConversionOptions effective) {
        AdfConversionResult<string> result = ProjectMarkdown(document, effective);
        MarkdownDocument value = MarkdownDocument.Parse(result.Value, new MarkdownLoadOptions {
            MaxInputCharacters = effective.Limits.MaxOutputCharacters, MaxNestingDepth = effective.Limits.MaxDepth
        });
        effective.Limits.CancellationToken.ThrowIfCancellationRequested();
        return new AdfConversionResult<MarkdownDocument>(value, result.Report.NativeDiagnostics);
    }

    private static AdfConversionResult<AdfDocument> ProjectAdf(MarkdownDocument markdown, AdfConversionOptions effective) {
        AdfGraphGuard.CheckMarkdown(markdown, effective.Limits);
        var diagnostics = new List<AdfConversionDiagnostic>();
        AdfDocument value = MarkdownToAdfConverter.Convert(markdown, diagnostics, effective);
        AdfGraphSafety.EnsureSafe(value, effective.Limits);
        if (effective.DestinationValidation != null) {
            AdfValidationResult validation = value.Validate(effective.DestinationValidation, effective.Limits.CancellationToken);
            foreach (AdfValidationIssue issue in validation.Issues) {
                AdfConversionSeverity severity = issue.Severity == AdfValidationSeverity.Error ? AdfConversionSeverity.Error :
                    issue.Severity == AdfValidationSeverity.Warning ? AdfConversionSeverity.Warning : AdfConversionSeverity.Information;
                diagnostics.Add(new AdfConversionDiagnostic(issue.Code, issue.Path, issue.Message, severity));
            }
        }
        return new AdfConversionResult<AdfDocument>(value, diagnostics);
    }

    private static void CheckOutputBytes(string text, AdfConversionOptions effective) {
        if (Encoding.UTF8.GetByteCount(text) > effective.MaxOutputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", effective.MaxOutputBytes, message: "ADF operation exceeded MaxOutputBytes.");
    }

    private static AdfConversionResult<T> Complete<T>(AdfConversionResult<T> result, AdfConversionOptions effective) where T : class {
        if (effective.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
        return result;
    }
}
