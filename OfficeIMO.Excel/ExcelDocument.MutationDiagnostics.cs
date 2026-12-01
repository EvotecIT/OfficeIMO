using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal IReadOnlyList<ExcelMutationDiagnostic> GetMutationDiagnostics(
            int maximumDiagnostics,
            CancellationToken cancellationToken = default) {
            CommitPendingStylesheet();
            var compatibility = _spreadSheetDocument.MarkupCompatibilityProcessSettings;
            FileFormatVersions version = compatibility.ProcessMode == MarkupCompatibilityProcessMode.NoProcess
                ? FileFormatVersions.Microsoft365 : compatibility.TargetFileFormatVersions;
            var validator = new OpenXmlValidator(version) {
                MaxNumberOfErrors = maximumDiagnostics
            };
            var grids = CollectLoadedWorksheetGrids();
            var reduced = new Dictionary<string, ExcelWorksheetGrid>(StringComparer.Ordinal);
            foreach (var entry in grids) {
                if (ExcelGridValidationShapes.Reduce(entry.Value) is { } grid) {
                    reduced.Add(entry.Key, grid);
                }
            }

            using FileStream snapshot = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-Mutation-", ".tmp", FileOptions.SequentialScan, out _);
            using (_spreadSheetDocument.Clone(snapshot)) { }

            if (reduced.Count == grids.Count && reduced.Count > 0
                && ReadDiagnostics(snapshot, reduced, validator, maximumDiagnostics, cancellationToken).Count == 0) {
                return Array.Empty<ExcelMutationDiagnostic>();
            }
            return ReadDiagnostics(snapshot, grids, validator, maximumDiagnostics, cancellationToken);
        }

        private static IReadOnlyList<ExcelMutationDiagnostic> ReadDiagnostics(
            Stream snapshot,
            IReadOnlyDictionary<string, ExcelWorksheetGrid> grids,
            OpenXmlValidator validator,
            int maximumDiagnostics,
            CancellationToken cancellationToken) {
            snapshot.Position = 0;
            using FileStream rewritten = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-Mutation-Validation-", ".tmp", FileOptions.SequentialScan, out _);
            Stream source = snapshot;
            if (grids.Count != 0) {
                RewritePackageWithOwnedParts(snapshot, rewritten, new Dictionary<string, OpenXmlElement>(), grids);
                rewritten.Position = 0;
                source = rewritten;
            }

            using SpreadsheetDocument document = SpreadsheetDocument.Open(source, false);
            var diagnostics = new List<ExcelMutationDiagnostic>();
            foreach (ValidationErrorInfo error in validator.Validate(document, cancellationToken)) {
                if (diagnostics.Count >= maximumDiagnostics) break;
                diagnostics.Add(new ExcelMutationDiagnostic(
                    "openxml-validation",
                    ExcelMutationDiagnosticSeverity.Error,
                    error.Description ?? "Open XML validation error.",
                    error.Part?.Uri.ToString()));
            }
            cancellationToken.ThrowIfCancellationRequested();
            return diagnostics;
        }
    }
}
