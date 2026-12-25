using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf.Diagnostics;

namespace OfficeIMO.Rtf;

public sealed partial class RtfDocument {
    private List<RtfConversionDiagnostic> _sourceNormalizationDiagnostics = new List<RtfConversionDiagnostic>();

    /// <summary>Writes normalized semantic RTF text.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the report of source content that cannot survive normalization, and
    /// <see cref="OfficeLossPolicy.Fail"/> refuses it. Set <see cref="RtfSaveOptions.PreserveSource"/> when the original syntax must survive.</remarks>
    /// <param name="options">Writer settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToRtf(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(options?.OnReport, (out OfficeConversionReport report) => {
            if (effective.PreserveSource) {
                cancellationToken.ThrowIfCancellationRequested();
                report = new RtfConversionReport();
                return OfficeIMO.Core.Internal.OfficeOutputBytes.Check(SourceRtf(), effective.Encoding, effective);
            }
            string text = WriteNormalized(effective, cancellationToken, out RtfConversionReport written);
            report = written;
            return OfficeIMO.Core.Internal.OfficeOutputBytes.Check(text, effective.Encoding, effective);
        });
    }

    /// <summary>Writes the semantic RTF, reports what normalization loses and applies the loss policy.</summary>
    private string WriteNormalized(RtfSaveOptions effective, CancellationToken cancellationToken, out RtfConversionReport report) {
        report = new RtfConversionReport();
        foreach (RtfConversionDiagnostic diagnostic in _sourceNormalizationDiagnostics) report.Add(diagnostic);
        report.Merge(GetStyleReferenceDiagnostics());
        if (PageSetup.Landscape && Sections.Any(section => section.PageSetup.DirectLandscape == false)) {
            report.Add(OfficeDiagnosticSeverity.Information, "RtfNormalizationOrientationDefaultsMaterialized",
                "Mixed portrait and landscape output stores orientation on each section because native RTF requires a portrait document default. Effective orientation is preserved; the document-wide landscape default is materialized.",
                RtfConversionAction.Preserved, sourcePath: "Document/PageSetup", feature: "LandscapeInheritance");
        }
        if (HtmlEncapsulation != null && (!effective.IncludeHtmlEncapsulation || !IsHtmlEncapsulationCurrent)) {
            report.Add(OfficeDiagnosticSeverity.Warning, "RtfNormalizationHtmlOmitted", "Original encapsulated HTML is omitted from semantic output because it is disabled or no longer corresponds to the edited document.", RtfConversionAction.Omitted, feature: "htmltag");
        }
        string text = Writing.RtfDocumentWriter.Write(this, effective, report, cancellationToken: cancellationToken);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return text;
    }

    internal void RecordUnboundDestination(string? destination, int position, bool isLoss) {
        destination ??= "unnamed";
        RecordUnbound("RtfNormalizationDestinationOmitted", "Source destination '" + destination + "'", destination, position, isLoss);
    }

    internal void RecordUnboundStyleSyntax(string name, int position, bool isDestination, bool isLoss) =>
        RecordUnbound(isDestination ? "RtfNormalizationStyleDestinationOmitted" : "RtfNormalizationStyleControlOmitted", "Style setting '" + name + "'", name, position, isLoss);

    internal void RecordRemovedControlCharacters() {
        const string code = "RtfNormalizationControlCharactersOmitted";
        if (_sourceNormalizationDiagnostics.Any(diagnostic => diagnostic.Code == code)) return;
        _sourceNormalizationDiagnostics.Add(new RtfConversionDiagnostic(OfficeDiagnosticSeverity.Warning, code,
            "The text holds control characters, which aren't kept.", RtfConversionAction.Omitted));
    }

    internal void RecordDroppedComplexScriptFormatting() =>
        _sourceNormalizationDiagnostics.Add(new RtfConversionDiagnostic(OfficeDiagnosticSeverity.Warning, "RtfNormalizationComplexScriptFormattingOmitted",
            "Right-to-left or complex-script text has its own font, size, bold or italic setting, which isn't kept.", RtfConversionAction.Omitted));

    private void RecordUnbound(string code, string subject, string name, int position, bool isLoss) =>
        _sourceNormalizationDiagnostics.Add(new RtfConversionDiagnostic(isLoss ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, code,
            subject + (isLoss ? " isn't kept." : " isn't kept, which changes nothing in this document."),
            isLoss ? RtfConversionAction.Omitted : RtfConversionAction.Preserved, "Source/" + position.ToString(CultureInfo.InvariantCulture), name));

    internal void RecordReadNormalizationDiagnostics(IEnumerable<RtfDiagnostic> diagnostics) {
        var report = new RtfConversionReport();
        report.AddReadDiagnostics(diagnostics.Where(diagnostic => diagnostic.Code != "RTF101"));
        _sourceNormalizationDiagnostics.AddRange(report.NativeDiagnostics);
    }
}
