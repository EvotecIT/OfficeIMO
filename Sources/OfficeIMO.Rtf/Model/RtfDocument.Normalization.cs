using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Rtf;

public sealed partial class RtfDocument {
    private List<RtfConversionDiagnostic> _sourceNormalizationDiagnostics = new List<RtfConversionDiagnostic>();

    /// <summary>Writes normalized semantic RTF with an operation-scoped report of source content that cannot survive normalization.</summary>
    /// <remarks>Use the read result's lossless APIs when original syntax must survive. Call ThrowIfLoss on this result before accepting strict semantic output.</remarks>
    public RtfConversionResult<string> ToRtf(RtfSaveOptions? options = null) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        string text = WriteNormalized(effective, CancellationToken.None, out RtfConversionReport report);
        return new RtfConversionResult<string>(OfficeOutputBytes.Check(text, effective.Encoding, effective), report);
    }

    /// <summary>Writes the semantic RTF, reports what normalization loses and applies the loss policy.</summary>
    private string WriteNormalized(RtfSaveOptions effective, CancellationToken cancellationToken, out RtfConversionReport report) {
        report = new RtfConversionReport();
        foreach (RtfConversionDiagnostic diagnostic in _sourceNormalizationDiagnostics) report.Add(diagnostic);
        report.Merge(GetStyleReferenceDiagnostics());
        if (PageSetup.Landscape && Sections.Any(section => section.PageSetup.DirectLandscape == false)) {
            report.Add(RtfConversionSeverity.Information, "RtfNormalizationOrientationDefaultsMaterialized",
                "Mixed portrait and landscape output stores orientation on each section because native RTF requires a portrait document default. Effective orientation is preserved; the document-wide landscape default is materialized.",
                RtfConversionAction.Preserved, sourcePath: "Document/PageSetup", feature: "LandscapeInheritance");
        }
        if (HtmlEncapsulation != null && (!effective.IncludeHtmlEncapsulation || !IsHtmlEncapsulationCurrent)) {
            report.Add(RtfConversionSeverity.Warning, "RtfNormalizationHtmlOmitted", "Original encapsulated HTML is omitted from semantic output because it is disabled or no longer corresponds to the edited document.", RtfConversionAction.Omitted, feature: "htmltag");
        }
        string text = Writing.RtfDocumentWriter.Write(this, effective, report, cancellationToken: cancellationToken);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return text;
    }

    internal void RecordUnboundDestination(string? destination, int position) {
        destination ??= "unnamed";
        _sourceNormalizationDiagnostics.Add(new RtfConversionDiagnostic(RtfConversionSeverity.Warning,
            "RtfNormalizationDestinationOmitted", "Source destination '" + destination + "' is not represented by the semantic model and is omitted by normalized writing.",
            RtfConversionAction.Omitted, "Source/" + position.ToString(CultureInfo.InvariantCulture), destination));
    }

    internal void RecordUnboundStyleSyntax(string name, int position, bool isDestination) {
        _sourceNormalizationDiagnostics.Add(new RtfConversionDiagnostic(RtfConversionSeverity.Warning,
            isDestination ? "RtfNormalizationStyleDestinationOmitted" : "RtfNormalizationStyleControlOmitted",
            "Source stylesheet syntax '" + name + "' is not represented by the semantic style model and is omitted by semantic conversion.",
            RtfConversionAction.Omitted, "Source/" + position.ToString(CultureInfo.InvariantCulture), name));
    }

    internal void RecordReadNormalizationDiagnostics(IEnumerable<RtfDiagnostic> diagnostics) {
        var report = new RtfConversionReport();
        report.AddReadDiagnostics(diagnostics.Where(diagnostic => diagnostic.Code != "RTF101"));
        _sourceNormalizationDiagnostics.AddRange(report.NativeDiagnostics);
    }
}
