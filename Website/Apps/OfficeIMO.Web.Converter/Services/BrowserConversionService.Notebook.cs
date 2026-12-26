using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Web.Converter.Models;
using OfficeIMO.Web.Fonts.Notebook;

namespace OfficeIMO.Web.Converter.Services;

internal sealed record BrowserNotebookSettings(bool HideCode, bool HideOutputs, string Title, string Author);

public sealed partial class BrowserConversionService {
    // Not a field of BrowserConversionService: a lambda in its static initializer makes the runtime load the types of
    // every other lambda in the class, and the Markdown and HTML tools run without the PDF engine those types are in.
    private static class NotebookFonts {
        internal static readonly OfficeRenderingProfile Profile = new("browser-notebook",
            new OfficeFontFaceCollection().Add("math", NotebookFontAssets.MathBytes));
        internal static readonly ManifestFontAsset[] Manifest = [
            new("STIX Two Math", NotebookFontAssets.MathSha256),
            new("Liberation Mono", NotebookFontAssets.MonospaceSha256)
        ];
    }

    private static PdfConversionPayload ConvertNotebookToPdfBytes(SelectedDocument file, BrowserPdfProfile profile,
        BrowserNotebookSettings? settings) {
        settings ??= new BrowserNotebookSettings(false, false, string.Empty, string.Empty);
        var load = JupyterLoadOptions.UntrustedDefaults;
        load.MaxInputBytes = MaxPackageBytes;
        using JupyterDocument notebook = JupyterDocument.Load(file.Bytes, load);
        PdfCreateOptions pdf = BrowserPortablePdfProfile.CreateOptions(profile);
        pdf.RenderingProfile(NotebookFonts.Profile, OfficeRenderingProfileApplyMode.Overlay);
        pdf.EmbedStandardFontSnapshot(PdfStandardFont.Courier, NotebookFontAssets.MonospaceBytes, "LiberationMono");
        pdf.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
        pdf.Properties.Title = string.IsNullOrWhiteSpace(settings.Title) ? null : settings.Title;
        pdf.Properties.Author = string.IsNullOrWhiteSpace(settings.Author) ? null : settings.Author;
        var options = new JupyterPdfExportOptions {
            IncludeCode = !settings.HideCode,
            IncludeOutputs = !settings.HideOutputs,
            MaxOutputBytes = BrowserPdfPolicy.MaxOutputBytes,
            MarkdownOptions = new MarkdownPdfExportOptions { PdfOptions = pdf }
        };
        PdfDocumentConversionResult conversion = notebook.ConvertToPdfWithEvidence(options, default);
        using PdfDocument document = conversion.Value;
        (byte[] bytes, PdfSerializationReport serialization) = SaveWithEvidence(conversion);
        PdfConversionReport findings = conversion.WithAdditionalWarnings(conversion.SourceConversionReports
            .SelectMany(static stage => stage.Diagnostics)
            .Select(static finding => new PdfConversionWarning(
                finding.Format ?? "OfficeIMO.Jupyter", finding.Code, finding.Location ?? string.Empty, finding.Message,
                finding.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                }, finding.LossKind))).Report;
        var limits = new ManifestLimits("browser", MaxPackageBytes, OutputBytes: BrowserPdfPolicy.MaxOutputBytes);
        byte[] configuration = JsonSerializer.SerializeToUtf8Bytes(settings, BrowserReportJsonContext.Default.BrowserNotebookSettings);
        string optionsFingerprint = Convert.ToHexStringLower(SHA256.HashData(configuration));
        return new PdfConversionPayload(bytes, findings, serialization,
            "OfficeIMO.Jupyter.Pdf", "portable-deterministic", limits, optionsFingerprint, NotebookFonts.Manifest);
    }
}
