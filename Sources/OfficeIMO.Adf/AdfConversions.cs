using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Adf;

public sealed partial class AdfDocument {
    /// <summary>Converts the document to the OfficeIMO Markdown model.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="AdfConversionReport"/>, also when nothing was lost and before a refused loss throws.</remarks>
    public MarkdownDocument ToMarkdown(AdfMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionOptions effective = options?.CreateEffective(cancellationToken) ?? AdfConversionOptions.Create(null, null, cancellationToken);
        var diagnostics = new List<AdfConversionDiagnostic>();
        MarkdownDocument markdown = AdfConversionRuntime.ProjectMarkdownDocument(this, effective, diagnostics);
        return AdfConversionRuntime.Complete(options, effective, markdown, diagnostics);
    }

    /// <summary>Renders the document as an HTML fragment through the OfficeIMO Markdown model.</summary>
    /// <remarks>The report always includes a warning for the intermediate Markdown projection, so <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion.</remarks>
    public string ToHtml(AdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        AdfConversionOptions effective = options?.CreateEffective(cancellationToken) ?? AdfConversionOptions.Create(null, null, cancellationToken);
        var diagnostics = new List<AdfConversionDiagnostic>();
        MarkdownDocument markdown = AdfConversionRuntime.ProjectMarkdownDocument(this, effective, diagnostics);
        diagnostics.Add(new AdfConversionDiagnostic(
            "ADF_TO_HTML_VIA_MARKDOWN",
            "$",
            "ADF is projected through the OfficeIMO Markdown model before HTML rendering.",
            OfficeDiagnosticSeverity.Warning));
        string html = markdown.ToHtml(options?.Html);
        AdfGraphGuard.Output(html, effective.Limits);
        AdfConversionRuntime.CheckOutputBytes(html, effective);
        return AdfConversionRuntime.Complete(options, effective, html, diagnostics);
    }
}

/// <summary>Converts Markdown and HTML into Atlassian Document Format.</summary>
public static class AdfConversionExtensions {
    /// <summary>Converts an OfficeIMO Markdown document to ADF.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="AdfConversionReport"/>, including any destination validation issues.</remarks>
    public static AdfDocument ToAdf(this MarkdownDocument document, MarkdownAdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        AdfConversionOptions effective = options?.CreateEffective(cancellationToken) ?? AdfConversionOptions.Create(null, null, cancellationToken);
        var diagnostics = new List<AdfConversionDiagnostic>();
        AdfDocument adf = AdfConversionRuntime.ProjectAdf(document, effective, diagnostics);
        return AdfConversionRuntime.Complete(options, effective, adf, diagnostics);
    }

    /// <summary>Converts prepared HTML to ADF through OfficeIMO.Markdown.Html.</summary>
    /// <remarks>The report includes any destination validation issues and always a warning for the intermediate Markdown projection, so <see cref="OfficeLossPolicy.Fail"/> always rejects this conversion.</remarks>
    public static AdfDocument ToAdf(this HtmlConversionDocument document, HtmlAdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        AdfConversionOptions effective = options?.CreateEffective(cancellationToken) ?? AdfConversionOptions.Create(null, null, cancellationToken);
        var diagnostics = new List<AdfConversionDiagnostic> {
            new AdfConversionDiagnostic(
                "ADF_HTML_VIA_MARKDOWN",
                "$",
                "HTML is projected through the OfficeIMO Markdown model before ADF generation.",
                OfficeDiagnosticSeverity.Warning)
        };
        MarkdownDocument markdown = document.ToMarkdown(options?.Markdown, cancellationToken);
        AdfDocument adf = AdfConversionRuntime.ProjectAdf(markdown, effective, diagnostics);
        return AdfConversionRuntime.Complete(options, effective, adf, diagnostics);
    }
}

internal static class AdfConversionRuntime {
    internal static string ProjectMarkdown(AdfDocument document, AdfConversionOptions effective, List<AdfConversionDiagnostic> diagnostics) {
        AdfGraphSafety.EnsureSafe(document, effective.Limits);
        string markdown = AdfToMarkdownConverter.Convert(document, effective, diagnostics);
        AdfGraphGuard.Output(markdown, effective.Limits);
        CheckOutputBytes(markdown, effective);
        return markdown;
    }

    internal static MarkdownDocument ProjectMarkdownDocument(AdfDocument document, AdfConversionOptions effective, List<AdfConversionDiagnostic> diagnostics) {
        string markdown = ProjectMarkdown(document, effective, diagnostics);
        MarkdownDocument value = MarkdownDocument.Parse(markdown, new MarkdownLoadOptions {
            MaxInputCharacters = effective.Limits.MaxOutputCharacters, MaxNestingDepth = effective.Limits.MaxDepth
        });
        ApplyTableLayouts(value, effective, diagnostics);
        effective.Limits.CancellationToken.ThrowIfCancellationRequested();
        return value;
    }

    // Markdown text can't carry merged cells or a second header row, so they are set on the parsed tables.
    private static void ApplyTableLayouts(MarkdownDocument document, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        List<AdfTableLayout> layouts = options.TableLayouts;
        if (!layouts.Exists(static layout => layout.NeedsModel)) return;
        var tables = new Dictionary<string, Queue<TableBlock>>(StringComparer.Ordinal);
        foreach (TableBlock table in document.DescendantsOfType<TableBlock>().ToArray()) {
            options.Limits.CancellationToken.ThrowIfCancellationRequested();
            string key = AdfTableLayout.GetKey(table);
            if (!tables.TryGetValue(key, out Queue<TableBlock>? sameText)) tables[key] = sameText = new Queue<TableBlock>();
            sameText.Enqueue(table);
        }
        foreach (AdfTableLayout layout in layouts) {
            options.Limits.CancellationToken.ThrowIfCancellationRequested();
            bool applied = false;
            // Tables without merged cells take their place too, because a later one may have the same text.
            foreach (string key in layout.IsNested ? Array.Empty<string>() : layout.GetTableKeys(options.Limits)) {
                if (tables.TryGetValue(key, out Queue<TableBlock>? sameText) && sameText.Count > 0) {
                    TableBlock table = sameText.Dequeue();
                    applied = layout.NeedsModel && layout.TryApply(table);
                }
            }
            if (applied || !layout.NeedsModel) continue;
            diagnostics.Add(new AdfConversionDiagnostic("ADF_TABLE_MERGED_CELLS_FLATTENED", layout.Path,
                "The table is not a plain Markdown table where it stands, so its merged cells and header rows were flattened.", OfficeDiagnosticSeverity.Warning));
        }
    }

    internal static AdfDocument ProjectAdf(MarkdownDocument markdown, AdfConversionOptions effective, List<AdfConversionDiagnostic> diagnostics) {
        AdfGraphGuard.CheckMarkdown(markdown, effective.Limits);
        AdfDocument value = MarkdownToAdfConverter.Convert(markdown, diagnostics, effective);
        AdfGraphSafety.EnsureSafe(value, effective.Limits);
        if (effective.DestinationValidation != null) {
            AdfValidationResult validation = value.Validate(effective.DestinationValidation, effective.Limits.CancellationToken);
            foreach (AdfValidationIssue issue in validation.Issues) {
                OfficeDiagnosticSeverity severity = issue.Severity == OfficeDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error :
                    issue.Severity == OfficeDiagnosticSeverity.Warning ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information;
                diagnostics.Add(new AdfConversionDiagnostic(issue.Code, issue.Path, issue.Message, severity));
            }
        }
        return value;
    }

    internal static void CheckOutputBytes(string text, AdfConversionOptions effective) {
        if (Encoding.UTF8.GetByteCount(text) > effective.MaxOutputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", effective.MaxOutputBytes, message: "ADF operation exceeded MaxOutputBytes.");
    }

    /// <summary>Delivers the report once, before a refused loss throws or before the value is returned.</summary>
    internal static T Complete<T>(OfficeOutputOptions? options, AdfConversionOptions effective, T value, IEnumerable<AdfConversionDiagnostic> diagnostics) {
        var report = new AdfConversionReport(diagnostics);
        options?.OnReport?.Invoke(report);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return value;
    }
}
