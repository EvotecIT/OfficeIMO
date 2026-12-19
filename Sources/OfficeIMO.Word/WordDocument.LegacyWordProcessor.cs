using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Word.Legacy;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private OfficeDiagnostic[] _legacyWordProcessorDiagnostics = Array.Empty<OfficeDiagnostic>();

    // WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write and Word for DOS sources. The document is
    // a new projection, so it is not associated with the source: saving needs an explicit destination and never replaces
    // the original file.
    private static WordDocument? TryLoadWordProcessor(byte[] bytes, string? sourceName, WordLoadOptions options,
        CancellationToken cancellationToken) {
        if (!options.AllowLegacyProjection || !options.ImportsWordProcessorFormats || !MayBeWordProcessor(bytes)) return null;
        WordProcessorImportOptions settings = options.LegacyImport.Clone();
        bool legacyLimitApplies = options.MaxLegacyInputBytes < settings.MaxInputBytes;
        if (legacyLimitApplies) settings.MaxInputBytes = options.MaxLegacyInputBytes;
        WordProcessorImportResult? imported;
        try {
            imported = WordProcessorImporter.TryImport(bytes, settings, sourceName, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (legacyLimitApplies && exception.LimitName == nameof(settings.MaxInputBytes)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Word, nameof(options.MaxLegacyInputBytes), exception.Limit, exception.Actual,
                exception.Message, exception);
        }
        if (imported == null) return null;
        WordDocument document = imported.Value;
        try {
            if (options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                throw new NotSupportedException("SaveOnDispose is not supported for imported legacy word-processor documents. Use an explicit Save operation.");
            }
            LegacyImportSecurity.Validate(imported.Report, options.PackageSecurity, "legacy word-processor document");
            cancellationToken.ThrowIfCancellationRequested();
            if (options.AccessMode == OfficeDocumentAccessMode.ReadOnly) {
                using var packageStream = new MemoryStream();
                // An internal package transition that only enforces read-only access, so the public loss gate must not block it.
                document.Save(packageStream, WordFileFormat.Docx, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report });
                document.Dispose();
                document = LoadProjectedLegacyDocPackage(packageStream.ToArray(), readOnly: true);
            }
            var diagnostics = new List<OfficeDiagnostic> {
                new("legacy-word-processor-imported", OfficeDiagnosticSeverity.Information,
                    $"Imported a {imported.Detection.Format} document ({imported.Detection.ProfileId}) with {imported.Report.Quality} quality.",
                    imported.Detection.ProfileId, "Word")
            };
            diagnostics.AddRange(imported.Report.Diagnostics);
            document._legacyWordProcessorDiagnostics = diagnostics.ToArray();
            if (options.LossPolicy == OfficeLossPolicy.Fail) document.CreateLoadReport(sourceName ?? "Word stream", TimeSpan.Zero).ThrowIfLoss();
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    // Only input no Word route owns: neither a ZIP package nor an OLE file with an Office document stream.
    private static bool MayBeWordProcessor(byte[] bytes) {
        if (WordDocumentLoadRouting.HasZipSignature(bytes)) return false;
        if (!OfficeCompoundDocumentDetector.HasCompoundSignature(bytes)) return true;
        try {
            return OfficeCompoundDocumentDetector.Detect(bytes, out _, preserveResourceLimits: true)
                == OfficeCompoundDocumentDetector.DocumentKind.UnknownCompound;
        } catch (OfficeCompoundStreamLimitExceededException) {
            return false;
        }
    }
}
