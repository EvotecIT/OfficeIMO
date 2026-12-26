using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Excel.IWork;
using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.Word;
using OfficeIMO.Word.IWork;

namespace OfficeIMO.Workflows.IWork;

/// <summary>Apple iWork conversion through the bounded source reader and the Office destination owners. Use it for a runner with its own read limits or acceptance policy; every <see cref="OfficeWorkflowRunner"/> runs these routes with the defaults.</summary>
public static partial class IWorkWorkflow {
    /// <summary>Creates a runner with iWork-to-Office and complete-editable-subset PDF routes.</summary>
    /// <remarks>Defaults reject partial editable reconstruction and visual previews without known full-document coverage. Local ZIP files and directory bundles, and provider ZIP streams, use captured inputs and publication-time source verification.</remarks>
    /// <param name="readOptions">iWork read limits and policies, or null for the defaults.</param>
    /// <param name="conversionOptions">Acceptance policy for reconstruction and previews, or null for the defaults.</param>
    /// <param name="includeBuiltInRoutes">
    /// True runs every built-in workflow route and operation as well. False runs only the iWork conversions, so a NativeAOT
    /// application compiles these converters and not every built-in format.
    /// </param>
    public static OfficeWorkflowRunner CreateRunner(IWorkLoadOptions? readOptions = null,
        IWorkConversionOptions? conversionOptions = null, bool includeBuiltInRoutes = true) {
        IReadOnlyList<OfficeWorkflowConversionRegistration> registrations = CreateRegistrations(readOptions, conversionOptions);
        return includeBuiltInRoutes ? new OfficeWorkflowRunner(null, null, registrations)
            : OfficeWorkflowRunner.ForRegisteredConversions(registrations);
    }

    // Captures independent read and acceptance options for registration alongside other format adapters.
    internal static IReadOnlyList<OfficeWorkflowConversionRegistration> CreateRegistrations(IWorkLoadOptions? readOptions = null,
        IWorkConversionOptions? conversionOptions = null) {
        IWorkLoadOptions reading = (readOptions ?? new IWorkLoadOptions { PreserveSourceRecords = false }).Snapshot();
        IWorkConversionOptions conversion = IWorkWorkflowOptions.SnapshotConversion(conversionOptions);
        var registrations = new List<OfficeWorkflowConversionRegistration> {
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("pages-docx", (input, output, limits, settings, token) => {
                using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Pages, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
                using WordDocument result = Convert(settings?.ConversionOptions ?? conversion, options => source.ToWord(options, token), out IWorkConversionReport report);
                return SaveWithEvidence(Evidence(report, source), () => result.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits)),
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("numbers-xlsx", (input, output, limits, settings, token) => {
                using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Numbers, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
                using ExcelDocument result = Convert(settings?.ConversionOptions ?? conversion, options => source.ToExcel(options, token), out IWorkConversionReport report);
                return SaveWithEvidence(Evidence(report, source), () => result.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits)),
            OfficeWorkflowConversionRegistration.Create<IWorkWorkflowOptions>("keynote-pptx", (input, output, limits, settings, token) => {
                using IWorkDocument source = IWorkDocument.Load(input, IWorkDocumentKind.Keynote, Bound(settings?.ReadOptions ?? reading, limits), cancellationToken: token);
                using PowerPointDocument result = Convert(settings?.ConversionOptions ?? conversion, options => source.ToPowerPoint(options, token), out IWorkConversionReport report);
                return SaveWithEvidence(Evidence(report, source), () => result.SaveAsync(output, cancellationToken: token).GetAwaiter().GetResult());
            }, (path, limits, settings) => DirectoryInput(path, Bound(settings?.ReadOptions ?? reading, limits), limits))
        };
        AddPdfRegistrations(registrations, reading, conversion);
        foreach (OfficeWorkflowConversionRegistration registration in registrations) {
            registration.WithCulture = (settings, culture) => {
                IWorkWorkflowOptions configured = (IWorkWorkflowOptions?)settings
                    ?? new IWorkWorkflowOptions { ReadOptions = reading.Clone(), ConversionOptions = conversion.Clone() };
                configured.ConversionOptions.Culture ??= culture;
                return configured;
            };
        }
        return Array.AsReadOnly(registrations.ToArray());
    }

    /// <summary>Converts through the public adapter entry point and keeps the report it hands to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
    private static T Convert<T>(IWorkConversionOptions options, Func<IWorkConversionOptions, T> convert, out IWorkConversionReport report) {
        IWorkConversionReport? delivered = null;
        IWorkConversionOptions reporting = options.Clone();
        reporting.OnReport = finished => delivered = (IWorkConversionReport)finished;
        T value = convert(reporting);
        report = delivered ?? throw new InvalidOperationException("The iWork adapter returned no conversion report.");
        return value;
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
        var snapshot = new IWorkDirectoryPackageSnapshot(path, reading, limits.MaxInputBytes);
        return new OfficeWorkflowStreamInput(Path.GetFileName(path), token => Task.Run(() => snapshot.OpenStream(token), token), null, OfficeWorkflowSourceSnapshotKind.DirectoryPackage, new DirectorySourceGuard(snapshot));
    }

    private sealed class DirectorySourceGuard(IWorkDirectoryPackageSnapshot snapshot) : IOfficePublicationGuard {
        public Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) =>
            Task.FromResult(snapshot.CanPublish(path, isDirectory, token));
    }

    private static IWorkLoadOptions Bound(IWorkLoadOptions options, OfficeOperationLimits limits) {
        IWorkLoadOptions copy = options.Clone();
        copy.MaxInputBytes = Math.Min(copy.MaxInputBytes, limits.MaxInputBytes);
        return copy;
    }

    private static OfficeWorkflowConversionEvidence Evidence(IWorkConversionReport report, IWorkDocument source) => new(report,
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
