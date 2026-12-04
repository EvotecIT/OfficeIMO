using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Checks the workbook after a transactional range mutation with the package validator, at the Office version
        /// whose compatibility branches the package reads (Microsoft 365 when it keeps them as written).
        /// </summary>
        internal IReadOnlyList<ExcelMutationDiagnostic> GetMutationDiagnostics(
            int maximumDiagnostics,
            CancellationToken cancellationToken = default) {
            CommitPendingStylesheet();
            OfficeOpenXmlFileFormatVersion version = ExcelPartRef.Workbook(this).CompatibilityTarget
                ?? OfficeOpenXmlFileFormatVersion.Microsoft365;
            var grids = CollectLoadedWorksheetGrids();

            using FileStream snapshot = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-Mutation-", ".tmp", FileOptions.SequentialScan, out _);
            CopyMaterializedPackage(snapshot);
            snapshot.Position = 0;
            using FileStream rewritten = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-Mutation-Validation-", ".tmp", FileOptions.SequentialScan, out _);
            Stream source = snapshot;
            if (grids.Count != 0) {
                RewritePackageWithOwnedParts(snapshot, rewritten, new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal), grids);
                rewritten.Position = 0;
                source = rewritten;
            }

            var diagnostics = new List<ExcelMutationDiagnostic>();
            foreach (ExcelPackageStructureIssue issue in ExcelPackageStructureValidator.Validate(
                source, maximumDiagnostics, cancellationToken, version)) {
                if (diagnostics.Count >= maximumDiagnostics) break;
                diagnostics.Add(new ExcelMutationDiagnostic(
                    "openxml-validation",
                    ExcelMutationDiagnosticSeverity.Error,
                    issue.Message,
                    issue.PartName));
            }
            cancellationToken.ThrowIfCancellationRequested();
            return diagnostics;
        }
    }
}
