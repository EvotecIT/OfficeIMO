using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static async Task<OfficeConversionReport> ConvertEmailArtifactAsync(Stream input, Stream output,
        OfficeConversionOptions settings, string routeId, CancellationToken token) {
        (EmailFileFormat expectedSource, EmailFileFormat target) = routeId switch {
            "email-msg-eml" => (EmailFileFormat.OutlookMsg, EmailFileFormat.Eml),
            "email-tnef-msg" => (EmailFileFormat.Tnef, EmailFileFormat.OutlookMsg),
            _ => throw new ArgumentOutOfRangeException(nameof(routeId))
        };
        var reader = new EmailDocumentReader(new EmailLoadOptions { MaxInputBytes = settings.MaxInputBytes });
        using EmailReadResult read = await reader.ReadDocumentAsync(input, settings.SourceName, token).ConfigureAwait(false);
        var diagnostics = read.Diagnostics.Select(ToOfficeEmailDiagnostic).ToList();
        if (read.Document.Format != expectedSource || read.HasErrors) {
            string message = read.Document.Format == expectedSource
                ? $"The {expectedSource} email artifact could not be read."
                : $"The conversion requires a {expectedSource} email artifact. Detected {read.Document.Format}.";
            diagnostics.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionInputUnsupported,
                OfficeDiagnosticSeverity.Error, message, format: "OfficeIMO.Email", lossKind: OfficeConversionLossKind.Failure));
            throw new OfficeConversionException(message,
                new OfficeConversionReport(settings.SourceName!, target.ToString(), diagnostics: diagnostics));
        }

        var readReport = new OfficeConversionReport(settings.SourceName!, target.ToString(), diagnostics: diagnostics);
        readReport.ThrowIfLoss();

        bool intoEml = target == EmailFileFormat.Eml;
        var writer = new EmailDocumentWriter(new EmailSaveOptions {
            IncludeBccHeader = intoEml,
            MaxOutputBytes = settings.MaxOutputBytes
        });
        bool acceptsSourceMetadataLoss = false;
        EmailSaveReport write;
        try {
            // EML preserves portable message content. Outlook-specific metadata remains in the source MSG.
            if (intoEml && settings.LossPolicy != OfficeLossPolicy.Fail && HasOnlySourceMetadataLoss(
                writer.AnalyzeConversion(read.Document, target).NativeDiagnostics)) {
                acceptsSourceMetadataLoss = true;
                writer = new EmailDocumentWriter(new EmailSaveOptions {
                    LossPolicy = OfficeLossPolicy.Report,
                    IncludeBccHeader = true,
                    MaxOutputBytes = settings.MaxOutputBytes
                });
            }
            write = await writer.WriteAsync(read.Document, output, target, token).ConfigureAwait(false);
        } catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Email) {
            throw OfficeConversionFailures.Output(readReport, error);
        }
        diagnostics.AddRange(write.NativeDiagnostics.Select(ToOfficeEmailDiagnostic));
        bool hasLoss = write.LossDisposition != EmailConversionLossDisposition.None || write.NativeDiagnostics.Any(IsEmailLoss);
        bool completed = write.SourceSelection != EmailArtifactSourceSelection.None && !write.HasErrors &&
            (!hasLoss || acceptsSourceMetadataLoss && HasOnlySourceMetadataLoss(write.NativeDiagnostics));
        var report = new OfficeConversionReport(settings.SourceName!, target.ToString(),
            itemsWritten: completed ? 1 : 0, diagnostics: diagnostics);
        if (!completed)
            throw new OfficeConversionException("The email artifact could not be written without semantic loss.", report);
        return report;
    }

    private static bool HasOnlySourceMetadataLoss(IReadOnlyList<EmailDiagnostic> diagnostics) {
        EmailDiagnostic[] losses = diagnostics.Where(IsEmailLoss).ToArray();
        return losses.Length != 0 && losses.All(diagnostic =>
            diagnostic.Code == EmailArtifactDiagnosticCodes.SourceMetadataNotRepresentedInEml);
    }

    private static bool IsEmailLoss(EmailDiagnostic diagnostic) => ProjectEmailLoss(diagnostic) != OfficeConversionLossKind.None;

    private static OfficeConversionLossKind ProjectEmailLoss(EmailDiagnostic diagnostic) =>
        diagnostic.LossKind == OfficeConversionLossKind.None && diagnostic.DataLossRisk != EmailDataLossRisk.None
            ? OfficeConversionLossKind.Unassessed : diagnostic.LossKind;

    private static OfficeDiagnostic ToOfficeEmailDiagnostic(EmailDiagnostic diagnostic) => new(diagnostic.Code,
        diagnostic.Severity switch {
            OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
            OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
            _ => OfficeDiagnosticSeverity.Information
        },
        string.IsNullOrWhiteSpace(diagnostic.Message) ? diagnostic.Code : diagnostic.Message,
        diagnostic.Location, "OfficeIMO.Email", ProjectEmailLoss(diagnostic));
}
