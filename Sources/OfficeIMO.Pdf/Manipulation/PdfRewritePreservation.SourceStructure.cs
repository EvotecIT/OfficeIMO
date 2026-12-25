namespace OfficeIMO.Pdf;

internal static partial class PdfRewritePreservation {
    private static void CompareSourceStructure(List<PdfRewritePreservationIssue> issues, PdfDocumentInfo original, PdfDocumentInfo rewritten, PdfRewritePreservationOptions options) {
        if (options.PreserveDocumentVersionState) {
            string? header = original.HeaderVersion, catalog = original.CatalogVersion, effective = original.EffectiveVersion;
            if (options.WriterFileVersion is { } writerVersion) {
                string raised = PdfFileAssembler.GetHeaderVersion(writerVersion);
                bool IsRaised(string? source, string? output) => output == raised && PdfDocumentInfo.IsOlderVersion(source, raised);
                if (IsRaised(header, rewritten.HeaderVersion)) {
                    header = raised;
                    if (IsRaised(catalog, rewritten.CatalogVersion)) catalog = raised;
                    if (PdfDocumentInfo.IsOlderVersion(effective, raised)) effective = raised;
                }
            }
            CompareString(issues, "SourceStructure.HeaderVersion", header, rewritten.HeaderVersion);
            CompareString(issues, "SourceStructure.CatalogVersion", catalog, rewritten.CatalogVersion);
            CompareString(issues, "SourceStructure.EffectiveVersion", effective, rewritten.EffectiveVersion);
        }

        if (!options.PreserveRevisionStructure) {
            return;
        }

        CompareMinimumCount(issues, "SourceStructure.StartXrefCount", original.Security.StartXrefCount, rewritten.Security.StartXrefCount, original.Security.StartXrefCount > 1);
        CompareMinimumCount(issues, "SourceStructure.RevisionCount", original.Security.RevisionCount, rewritten.Security.RevisionCount, original.Security.RevisionCount > 1);
        CompareBooleanMarker(issues, "SourceStructure.PreviousRevision", original.Security.HasPreviousRevision, rewritten.Security.HasPreviousRevision, true);
        CompareBooleanMarker(issues, "SourceStructure.IncrementalUpdates", original.Security.HasIncrementalUpdates, rewritten.Security.HasIncrementalUpdates, true);
        CompareBooleanMarker(issues, "SourceStructure.XrefStreams", original.Security.HasXrefStreams, rewritten.Security.HasXrefStreams, true);
        CompareBooleanMarker(issues, "SourceStructure.ObjectStreams", original.Security.HasObjectStreams, rewritten.Security.HasObjectStreams, true);
    }
}
