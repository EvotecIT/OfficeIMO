using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static void ValidateEpubReaderOutput(OfficeConversionOptions options) {
        options.EpubSave?.Validate();
        if (options.EpubProfile == EpubReaderProfile.Standard) return;
        if (!string.Equals(Path.GetExtension(options.TargetName), ".epub", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("EPUB reader profiles require EPUB output.", nameof(options));
        EpubSaveOptions.ValidateReaderOutputPath(options.TargetName!, options.EpubProfile);
    }

    private static OfficeConversionReport WriteReaderProfileEpub(Stream input, Stream output,
        OfficeConversionOptions options, long maximumInputBytes, CancellationToken token) {
        using var publication = ReadProfileEpub(input, maximumInputBytes, token);
        try {
            EpubWriteReport result = WriteProfileEpub(publication, output, options, token);
            return new OfficeConversionReport(options.SourceName!, options.TargetName!, itemsWritten: 1, diagnostics: result.Diagnostics);
        } catch (Exception error) when (options.EpubProfile == EpubReaderProfile.SendToKindle &&
            error is InvalidDataException or OfficeInvalidFileException or OfficeLimitExceededException or NotSupportedException
                or System.Xml.XmlException && !OfficeOutputLimit.Is(error)) {
            var preflight = publication.Preflight(CreateReaderSaveOptions(options), token);
            var findings = EpubPublication.ReaderPreflightDiagnostics(preflight.Checks.Where(check =>
                check.Code.StartsWith("send-to-kindle-", StringComparison.Ordinal)));
            var report = new OfficeConversionReport(options.SourceName!, options.TargetName!, diagnostics: findings.Append(
                new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionInputUnsupported, OfficeDiagnosticSeverity.Error, error.Message,
                    format: "OfficeIMO.Epub", lossKind: OfficeConversionLossKind.Failure)));
            throw new OfficeConversionException(error.Message, report, error);
        }
    }

    private static OfficeConversionReport ApplyConvertedEpubReaderProfile(Stream staged, OfficeConversionOptions options,
        OfficeConversionReport report, CancellationToken token) {
        EpubWriteReport result = null!;
        OfficeConversionFailures.Run(report, () => {
            staged.Position = 0;
            using var publication = ReadProfileEpub(staged, options.MaxOutputBytes, token);
            staged.Position = 0;
            staged.SetLength(0);
            result = WriteProfileEpub(publication, staged, options, token);
        });
        return new OfficeConversionReport(report.Source, report.Target, report.OutputPath, report.ItemsWritten,
            report.Elapsed, report.Diagnostics.Concat(result.Diagnostics));
    }

    private static EpubPublication ReadProfileEpub(Stream input, long maximumInputBytes, CancellationToken token) =>
        EpubPublication.Load(input, new EpubPublicationLoadOptions { MaxInputBytes = maximumInputBytes }, token);

    private static EpubWriteReport WriteProfileEpub(EpubPublication publication, Stream output,
        OfficeConversionOptions options, CancellationToken token) =>
        publication.WriteStaged(output, CreateReaderSaveOptions(options), token);

    // The conversion's own output limit and loss policy apply, so the nested ones never decide.
    private static EpubSaveOptions CreateReaderSaveOptions(OfficeConversionOptions options) {
        EpubSaveOptions save = options.EpubSave?.Clone() ?? new EpubSaveOptions();
        save.MaxOutputBytes = options.MaxOutputBytes;
        save.LossPolicy = OfficeLossPolicy.Report;
        return save;
    }
}
