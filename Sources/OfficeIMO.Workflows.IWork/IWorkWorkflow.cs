using System.Globalization;
using OfficeIMO.Excel.IWork;
using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.Word.IWork;

namespace OfficeIMO.Workflows.IWork;

/// <summary>Opt-in Apple iWork conversion using the bounded source reader and existing Office destination owners.</summary>
public static partial class IWorkWorkflow {
    /// <summary>Creates a runner with iWork-to-Office and complete-editable-subset PDF routes.</summary>
    /// <remarks>Defaults reject partial editable reconstruction and visual previews without known full-document coverage. Local ZIP files and directory bundles, and provider ZIP streams, use captured inputs and publication-time source verification.</remarks>
    public static OfficeWorkflowRunner CreateRunner(IWorkLoadOptions? readOptions = null,
        IWorkConversionOptions? conversionOptions = null) => new(null, null, conversions: CreateRegistrations(readOptions, conversionOptions));

    /// <summary>Captures independent read and acceptance options for registration alongside other format adapters.</summary>
    public static IReadOnlyList<OfficeWorkflowConversionRegistration> CreateRegistrations(IWorkLoadOptions? readOptions = null,
        IWorkConversionOptions? conversionOptions = null) {
        IWorkLoadOptions reading = (readOptions ?? new IWorkLoadOptions { PreserveSourceRecords = false }).Snapshot();
        IWorkConversionOptions conversion = IWorkWorkflowOptions.SnapshotConversion(conversionOptions);
        var registrations = new List<OfficeWorkflowConversionRegistration> {
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("pages-docx", (input, output, limits, settings, token) => {
                using PagesToWordResult result = IWorkSourceDocument.Load(input, IWorkDocumentKind.Pages, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token).ToWord(settings?.ConversionOptions ?? conversion, cancellationToken: token);
                return SaveWithEvidence(Evidence(result.Report, result.Source), () => result.Value.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits)),
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("numbers-xlsx", (input, output, limits, settings, token) => {
                using NumbersToExcelResult result = IWorkSourceDocument.Load(input, IWorkDocumentKind.Numbers, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token).ToExcel(settings?.ConversionOptions ?? conversion, cancellationToken: token);
                return SaveWithEvidence(Evidence(result.Report, result.Source), () => result.Value.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits)),
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("keynote-pptx", (input, output, limits, settings, token) => {
                using KeynoteToPowerPointResult result = IWorkSourceDocument.Load(input, IWorkDocumentKind.Keynote, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token).ToPowerPoint(settings?.ConversionOptions ?? conversion, cancellationToken: token);
                return SaveWithEvidence(Evidence(result.Report, result.Source), () => result.Value.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits))
        };
        AddPdfRegistrations(registrations, reading, conversion);
        return Array.AsReadOnly(registrations.ToArray());
    }

    private static OfficeWorkflowConversionEvidence SaveWithEvidence(OfficeWorkflowConversionEvidence evidence, Action save) {
        try {
            save();
            return evidence;
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            throw new OfficeConversionException(exception.Message, evidence, exception);
        }
    }

    private static OfficeWorkflowStreamInput DirectoryInput(string path, IWorkLoadOptions reading, OfficeOperationLimits limits) {
        var snapshot = new IWorkDirectoryPackageSnapshot(path, reading, limits.MaximumInputBytes);
        return new OfficeWorkflowStreamInput(Path.GetFileName(path), token => Task.Run(() => snapshot.OpenStream(token), token), null, OfficeWorkflowSourceSnapshotKind.DirectoryPackage, new DirectorySourceGuard(snapshot));
    }

    private sealed class DirectorySourceGuard(IWorkDirectoryPackageSnapshot snapshot) : IOfficePublicationGuard {
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) =>
            Task.FromResult(snapshot.CanPublish(path, isDirectory, token));
    }

    private static IWorkLoadOptions Bound(IWorkLoadOptions options, OfficeOperationLimits limits) {
        IWorkLoadOptions copy = options.Clone();
        copy.MaxPackageBytes = Math.Min(copy.MaxPackageBytes, limits.MaximumInputBytes);
        return copy;
    }

    private static OfficeWorkflowConversionEvidence Evidence(IWorkConversionReport report, IWorkSourceDocument source) => new(report,
        new Dictionary<string, string>(StringComparer.Ordinal) {
            ["packageContentSha256"] = source.ComputePackageContentHash(),
            ["sourceKind"] = report.SourceKind.ToString(),
            ["projectionKind"] = report.ProjectionKind.ToString(),
            ["producerBuildVersions"] = string.Join(", ", report.BuildVersions),
            ["totalRecordCount"] = report.TotalRecordCount.ToString(CultureInfo.InvariantCulture),
            ["unassessedRecordCount"] = report.UnassessedRecordCount.ToString(CultureInfo.InvariantCulture),
            ["reconstructedItemCount"] = report.ReconstructedItemCount.ToString(CultureInfo.InvariantCulture),
            ["sourceUnitCount"] = report.SourceUnits.Count.ToString(CultureInfo.InvariantCulture),
            ["reconstructedSourceUnitCount"] = report.SourceUnitCounts.Sum(count => count.ReconstructedCount).ToString(CultureInfo.InvariantCulture),
            ["omittedSourceUnitCount"] = report.SourceUnitCounts.Sum(count => count.OmittedCount).ToString(CultureInfo.InvariantCulture),
            ["unassessedSourceUnitCount"] = report.SourceUnitCounts.Sum(count => count.UnassessedCount).ToString(CultureInfo.InvariantCulture),
            ["sourceReferenceIssueCount"] = report.SourceReferenceIssues.Count.ToString(CultureInfo.InvariantCulture),
            ["sourceDeclarationIssueCount"] = report.SourceDeclarationIssues.Count.ToString(CultureInfo.InvariantCulture),
            ["omittedCellCommentCount"] = report.CellFidelityIssues.Count(issue => issue.CommentOmitted).ToString(CultureInfo.InvariantCulture),
            ["cellFidelityIssueCount"] = report.CellFidelityIssues.Count.ToString(CultureInfo.InvariantCulture),
            ["approximateNumericCellCount"] = report.CellFidelityIssues.Count(issue => issue.NumericValueIsApproximate).ToString(CultureInfo.InvariantCulture),
            ["sourceCellIssueCount"] = report.SourceCellIssues.Count.ToString(CultureInfo.InvariantCulture),
            ["sourceMissingReferenceTargetCount"] = report.SourceReferenceIssues.Count(issue => issue.Kind == IWorkSourceReferenceIssueKind.MissingTarget).ToString(CultureInfo.InvariantCulture),
            ["sourceMalformedReferenceCount"] = report.SourceReferenceIssues.Count(issue => issue.Kind == IWorkSourceReferenceIssueKind.MalformedReference).ToString(CultureInfo.InvariantCulture),
            ["sourceRejectedReferenceSetCount"] = report.SourceReferenceIssues.Count(issue => issue.Kind == IWorkSourceReferenceIssueKind.RejectedReferenceSet).ToString(CultureInfo.InvariantCulture),
            ["sourceUnexpectedReferenceTargetTypeCount"] = report.SourceReferenceIssues.Count(issue => issue.Kind == IWorkSourceReferenceIssueKind.UnexpectedTargetType).ToString(CultureInfo.InvariantCulture),
            ["sourceFormulaCellCount"] = report.FormulaSummary.TotalCount.ToString(CultureInfo.InvariantCulture),
            ["sourceCompleteFormulaExpressionCount"] = report.FormulaSummary.CompleteExpressionCount.ToString(CultureInfo.InvariantCulture),
            ["sourceIncompleteFormulaExpressionCount"] = report.FormulaSummary.IncompleteExpressionCount.ToString(CultureInfo.InvariantCulture),
            ["sourceUnassessedFormulaExpressionCount"] = report.FormulaSummary.UnassessedExpressionCount.ToString(CultureInfo.InvariantCulture),
            ["sourceCompleteFormulaCacheCount"] = report.FormulaSummary.CompleteCacheCount.ToString(CultureInfo.InvariantCulture),
            ["sourcePartialFormulaCacheCount"] = report.FormulaSummary.PartialCacheCount.ToString(CultureInfo.InvariantCulture),
            ["sourceApproximateFormulaCacheCount"] = report.FormulaSummary.ApproximateCacheCount.ToString(CultureInfo.InvariantCulture),
            ["sourceMissingFormulaCacheCount"] = report.FormulaSummary.MissingCacheCount.ToString(CultureInfo.InvariantCulture),
            ["sourceUnassessedFormulaCacheCount"] = report.FormulaSummary.UnassessedCacheCount.ToString(CultureInfo.InvariantCulture),
            ["partialEditableReconstruction"] = report.IsPartialEditableReconstruction.ToString(),
            ["visualCoverage"] = report.VisualPreview?.Coverage.ToString() ?? "NotApplicable"
        });
}
