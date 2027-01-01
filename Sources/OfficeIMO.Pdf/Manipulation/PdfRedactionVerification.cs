namespace OfficeIMO.Pdf;

/// <summary>
/// Provides reusable post-redaction checks for removed and retained PDF text markers.
/// </summary>
internal static partial class PdfRedactionVerification {
    /// <summary>
    /// Verifies a redacted PDF using the supplied redaction verification profile.
    /// </summary>
    public static PdfRedactionVerificationReport Verify(
        byte[] redactedPdf,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        Guard.NotNull(redactedPdf, nameof(redactedPdf));
        Guard.NotNull(options, nameof(options));
        options.CancellationToken.ThrowIfCancellationRequested();

        PdfLoadOptions effectiveReadOptions = PdfLoadOptions.WithArtifactText(readOptions);
        PdfReadDocument readDocument = PdfReadDocument.Open(redactedPdf, effectiveReadOptions, options.CancellationToken);
        string extractedText = readDocument.ExtractText(cancellationToken: cancellationToken);
        options.CancellationToken.ThrowIfCancellationRequested();
        string rawPdf = options.CheckRawPdfBytes ? PdfEncoding.Latin1GetString(redactedPdf) : string.Empty;
        var issues = new List<PdfRedactionVerificationIssue>();
        var externalResults = new List<PdfRedactionExternalValidationResult>();
        bool decodedPdfStreamsChecked = options.CheckDecodedPdfStreams || options.RequireCompleteStreamInspection;
        bool failOnUndecodablePdfStreams = options.FailOnUndecodablePdfStreams || options.RequireCompleteStreamInspection;

        if (decodedPdfStreamsChecked &&
            failOnUndecodablePdfStreams &&
            (options.RemovedTextMarkers.Count > 0 || options.RequireCompleteStreamInspection)) {
            issues.AddRange(FindUndecodableStreamIssues(redactedPdf, effectiveReadOptions, options.CancellationToken));
        }

        IReadOnlyCollection<string> annotationTexts = Array.Empty<string>(), fieldTexts = Array.Empty<string>();
        if (options.RemovedTextMarkers.Count > 0) {
            var textStreams = new PdfTextStreamReader(readDocument.Objects, new PdfDecodedStreamBudget(readDocument.ReadOptions.Limits));
            annotationTexts = PdfDocumentDataText.GetStoredAnnotationTexts(readDocument, textStreams, options.CancellationToken);
            fieldTexts = PdfDocumentDataText.GetStoredFieldTexts(readDocument, textStreams, options.CancellationToken);
            // The stream scan skips some streams, so this is reported even when the scan runs.
            if (textStreams.OversizedCount > 0) {
                issues.Add(new PdfRedactionVerificationIssue("UninspectedText", string.Empty,
                    textStreams.OversizedCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " text stream(s) of annotations or form fields exceed the decoded stream limit and could not be checked."));
            }
        }
        StringComparison markerComparison = options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        byte[][][] markerEncodings = options.RemovedTextMarkers
            .Select(marker => string.IsNullOrEmpty(marker) ? Array.Empty<byte[]>() : BuildMarkerEncodings(marker, options.MatchCase)).ToArray();
        var encodedMarkers = new bool[markerEncodings.Length];
        if (options.CheckEncodedPdfStrings && markerEncodings.Length > 0)
            FindMarkers(redactedPdf, markerEncodings, encodedMarkers, options.MatchCase, options.CancellationToken);
        bool[] decodedMarkers = decodedPdfStreamsChecked && markerEncodings.Length > 0
            ? FindDecodedStreamMarkers(redactedPdf, markerEncodings, options.MatchCase, effectiveReadOptions, options.CancellationToken)
            : new bool[markerEncodings.Length];
        for (int i = 0; i < options.RemovedTextMarkers.Count; i++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            string marker = options.RemovedTextMarkers[i];
            if (ContainsMarker(extractedText, marker, options.MatchCase)) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedTextMarker",
                    marker,
                    "Removed text marker remains extractable after redaction: " + marker));
            }

            if (!string.IsNullOrEmpty(marker) && annotationTexts.Any(text => PdfTextSearchNormalization.Contains(text, marker, markerComparison))) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedAnnotationMarker",
                    marker,
                    "Removed text marker remains in the contents of an annotation after redaction: " + marker));
            }

            if (!string.IsNullOrEmpty(marker) && fieldTexts.Any(text => PdfTextSearchNormalization.Contains(text, marker, markerComparison))) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedFormFieldMarker",
                    marker,
                    "Removed text marker remains in the value of a form field after redaction: " + marker));
            }

            if (options.CheckRawPdfBytes && ContainsMarker(rawPdf, marker, options.MatchCase)) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedRawMarker",
                    marker,
                    "Removed text marker remains in raw rewritten PDF bytes: " + marker));
            }

            if (encodedMarkers[i]) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedEncodedMarker",
                    marker,
                    "Removed text marker remains in encoded rewritten PDF string bytes: " + marker));
            }

            if (decodedMarkers[i]) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RemovedDecodedStreamMarker",
                    marker,
                    "Removed text marker remains in a decoded rewritten PDF stream: " + marker));
            }
        }

        for (int i = 0; i < options.RetainedTextMarkers.Count; i++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            string marker = options.RetainedTextMarkers[i];
            if (!ContainsMarker(extractedText, marker, options.MatchCase)) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RetainedTextMarker",
                    marker,
                    "Expected retained text marker is not extractable after redaction: " + marker));
            }
        }

        if (options.CheckManagedRendering) {
            // Every page is rendered in batches within the per-call page limit; the output byte limit spans all batches.
            const int batchPages = 100;
            var renderOptions = new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg, ContinueOnError = true, MaxOutputs = batchPages };
            PdfReadDocument rendered = PdfReadDocument.Open(redactedPdf, effectiveReadOptions, options.CancellationToken);
            int pageCount = rendered.Pages.Count;
            long totalOutputBytes = 0;
            for (int first = 1; first <= pageCount; first += batchPages) {
                renderOptions.PageSelector = OfficePageSelector.FromRange(first, Math.Min(pageCount, first + batchPages - 1));
                foreach (PdfPageRenderResult render in PdfImageExportEngine.RenderPages(_ => rendered, renderOptions, options.CancellationToken)) {
                    totalOutputBytes = checked(totalOutputBytes + render.OutputByteLength);
                    if (totalOutputBytes > renderOptions.MaxOutputBytes)
                        throw PdfReadLimit.RenderOutputExceeded(nameof(renderOptions.MaxOutputBytes), renderOptions.MaxOutputBytes, totalOutputBytes);
                    if (!render.Succeeded) {
                        string page = render.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                        issues.Add(new PdfRedactionVerificationIssue("ManagedRendering", page, "Managed rendering failed for redacted page " + page + ": " + string.Join("; ", render.Diagnostics)));
                    }
                }
            }
        }

        for (int i = 0; i < options.ExternalValidators.Count; i++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            IPdfRedactionExternalValidator validator = options.ExternalValidators[i];
            byte[] validatorInput = (byte[])redactedPdf.Clone();
            PdfRedactionExternalValidationResult result = validator is IPdfRedactionCancellationAwareExternalValidator cancellationAware
                ? cancellationAware.Validate(validatorInput, options.CancellationToken)
                : validator.Validate(validatorInput);
            externalResults.Add(result);
            if (!result.IsValid) issues.Add(new PdfRedactionVerificationIssue("ExternalValidation", result.ValidatorName, "External redaction validation failed for " + result.ValidatorName + (string.IsNullOrWhiteSpace(result.Diagnostic) ? "." : ": " + result.Diagnostic)));
        }

        options.CancellationToken.ThrowIfCancellationRequested();

        return new PdfRedactionVerificationReport(extractedText, options.CheckRawPdfBytes, options.CheckEncodedPdfStrings, decodedPdfStreamsChecked, options.RequireCompleteStreamInspection, options.CheckManagedRendering, externalResults.AsReadOnly(), issues.AsReadOnly());
    }

    /// <summary>
    /// Verifies configured markers and proves that the reviewed plan no longer finds text, image,
    /// or annotation intersections in the rewritten document.
    /// </summary>
    /// <remarks>
    /// The plan fingerprint binds review and application to the original source through
    /// <c>Apply(PdfRedactionPlan)</c>. This method verifies the supplied rewritten artifact's
    /// page shape and residual content; it does not independently prove rewrite lineage.
    /// </remarks>
    public static PdfRedactionVerificationReport VerifyAppliedPlan(
        byte[] redactedPdf,
        PdfRedactionPlan reviewedPlan,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        return VerifyAppliedPlan(
            redactedPdf,
            reviewedPlan,
            options,
            readOptions,
            Array.Empty<PdfRedactionMatch>());
    }

    internal static PdfRedactionVerificationReport VerifyAppliedPlan(
        byte[] redactedPdf,
        PdfRedactionPlan reviewedPlan,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions,
        IReadOnlyList<PdfRedactionMatch> appliedImageMatches,
        bool allowWiderRemoval = false,
        PdfRedactionReadPages? readPages = null) =>
        VerifyAppliedPlan(redactedPdf, reviewedPlan, options, readOptions, appliedImageMatches, allowWiderRemoval, readPages, out _);

    /// <summary>
    /// Checks the rewritten file. <paramref name="readPages"/> is an empty record that receives what the check reads of it, and
    /// <paramref name="residualPlan"/> is what is left in the reviewed areas, or null when the pages could not be compared.
    /// </summary>
    internal static PdfRedactionVerificationReport VerifyAppliedPlan(
        byte[] redactedPdf,
        PdfRedactionPlan reviewedPlan,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions,
        IReadOnlyList<PdfRedactionMatch> appliedImageMatches,
        bool allowWiderRemoval,
        PdfRedactionReadPages? readPages,
        out PdfRedactionPlan? residualPlan) {
        Guard.NotNull(reviewedPlan, nameof(reviewedPlan));
        readOptions = PdfLoadOptions.WithArtifactText(readOptions);
        options.CancellationToken.ThrowIfCancellationRequested();
        PdfRedactionVerificationReport markerReport = Verify(redactedPdf, options, readOptions);
        PdfDocumentPreflight rewrittenPreflight = PdfInspector.Preflight(redactedPdf, readOptions, options.CancellationToken);
        var issues = new List<PdfRedactionVerificationIssue>(markerReport.Issues);
        PdfDiagnosticFinding[] reviewedBlockingFindings = reviewedPlan.Findings
            .Where(static finding => finding.Severity == OfficeDiagnosticSeverity.Error)
            .ToArray();
        if (!reviewedPlan.Preflight.CanReadLogicalObjects || reviewedBlockingFindings.Length > 0) {
            string detail = reviewedBlockingFindings.Length == 0
                ? string.Join(" ", reviewedPlan.Preflight.GetCapabilityDiagnostics(PdfPreflightCapability.ReadLogicalObjects))
                : string.Join(" ", reviewedBlockingFindings.Select(static finding => finding.Message));
            issues.Add(new PdfRedactionVerificationIssue(
                "ReviewedRedactionPlanBlocked",
                "ReviewedSource",
                "The original redaction plan was blocked and cannot provide redaction proof." +
                (string.IsNullOrWhiteSpace(detail) ? string.Empty : " " + detail)));
        }
        if (reviewedPlan.Areas.Count > 0 && reviewedPlan.MatchesSource(redactedPdf)) {
            // The file's own artwork can look like a redaction mark, so residual content alone can't tell.
            issues.Add(new PdfRedactionVerificationIssue(
                "RedactionPlanNotApplied",
                "ReviewedSource",
                "The verified file is the reviewed source itself. The redaction plan has not been applied to it."));
        }
        int? reviewedPageCount = reviewedPlan.Preflight.UncheckedDocumentInfo?.PageCount;
        int? rewrittenPageCount = rewrittenPreflight.UncheckedDocumentInfo?.PageCount;
        bool pageIdentityMatches = true;
        PdfReadDocument? rewrittenDocument = null;
        PdfReadDocument OpenRewritten() => rewrittenDocument ??= PdfReadDocument.Open(redactedPdf, readOptions, options.CancellationToken);
        if (reviewedPageCount.HasValue &&
            rewrittenPageCount.HasValue &&
            reviewedPageCount.Value != rewrittenPageCount.Value) {
            pageIdentityMatches = false;
            issues.Add(new PdfRedactionVerificationIssue(
                "RedactionPlanPageCountChanged",
                "ReviewedPages",
                $"The reviewed PDF had {reviewedPageCount.Value} page(s), but the rewritten PDF has {rewrittenPageCount.Value}. Redaction verification requires the reviewed page set to be preserved."));
        }

        if (pageIdentityMatches && !allowWiderRemoval &&
            reviewedPlan.PageIdentities.Count > 0 &&
            rewrittenPreflight.CanReadLogicalObjects) {
            IReadOnlyList<string> rewrittenPageIdentities = PdfRedactionPlan.CapturePageIdentities(
                OpenRewritten(),
                reviewedPlan.Areas,
                reviewedPlan.ReviewedTextObjectScopes,
                reviewedPlan.ClearedFields,
                readPages);
            if (!reviewedPlan.PageIdentities.SequenceEqual(rewrittenPageIdentities, StringComparer.Ordinal)) {
                pageIdentityMatches = false;
                issues.Add(new PdfRedactionVerificationIssue(
                    "RedactionPlanPageIdentityChanged",
                    "ReviewedPages",
                    "The rewritten PDF changed reviewed page content outside the redaction areas, page order, rotation, MediaBox, CropBox, or UserUnit. Redaction verification will not reuse reviewed geometry against a different page identity."));
            }
        }

        if (rewrittenPageCount.HasValue) {
            foreach (int missingPageNumber in reviewedPlan.Areas
                .Select(static area => area.PageNumber)
                .Where(pageNumber => pageNumber < 1 || pageNumber > rewrittenPageCount.Value)
                .Distinct()
                .OrderBy(static pageNumber => pageNumber)) {
                issues.Add(new PdfRedactionVerificationIssue(
                    "RedactionPlanPageMissing",
                    "Page:" + missingPageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    $"Reviewed redaction page {missingPageNumber} does not exist in the rewritten PDF."));
            }
        }

        residualPlan = reviewedPlan.Areas.Count == 0 || !pageIdentityMatches
            ? null
            : PdfRedactionPlanner.PlanForVerification(redactedPdf, reviewedPlan.Areas, readOptions,
                rewrittenPreflight, rewrittenPreflight.CanReadLogicalObjects ? OpenRewritten() : null, readPages, options.CancellationToken);
        bool hasResidualText = residualPlan is not null &&
            !residualPlan.Matches.Any(static match => match.Kind == PdfRedactionMatchKind.TextBlock) &&
            HasResidualTextIntersection(OpenRewritten(), reviewedPlan.Areas, options.CancellationToken);

        PdfDiagnosticFinding[] blockingFindings = (residualPlan?.Findings ?? Array.Empty<PdfDiagnosticFinding>())
            .Where(static finding => finding.Severity == OfficeDiagnosticSeverity.Error)
            .ToArray();
        if (!rewrittenPreflight.CanReadLogicalObjects || blockingFindings.Length > 0) {
            string detail = blockingFindings.Length == 0
                ? string.Join(" ", rewrittenPreflight.GetCapabilityDiagnostics(PdfPreflightCapability.ReadLogicalObjects))
                : string.Join(" ", blockingFindings.Select(static finding => finding.Message));
            issues.Add(new PdfRedactionVerificationIssue(
                "RedactionPlanInspectionBlocked",
                "ReviewedAreas",
                "The rewritten PDF could not be inspected for residual content inside the reviewed redaction areas." +
                (string.IsNullOrWhiteSpace(detail) ? string.Empty : " " + detail)));
        }

        if (rewrittenPreflight.CanReadLogicalObjects) {
            issues.AddRange(PdfRedactionApplier.FindSearchResidue(redactedPdf, reviewedPlan, readOptions, options.CancellationToken));
            issues.AddRange(PdfRedactionApplier.FindRedactedContentOutsidePages(redactedPdf, reviewedPlan, readOptions, options.CancellationToken));
            issues.AddRange(PdfRedactionApplier.FindAlternateTextAroundRemovedContent(redactedPdf, reviewedPlan, readOptions, options.CancellationToken));
        }

        if (hasResidualText) {
            issues.Add(new PdfRedactionVerificationIssue(
                "RedactionPlanResidual",
                "TextBlock",
                "The rewritten PDF still contains text inside a reviewed redaction area."));
        }

        IReadOnlyList<PdfRedactionMatch> unverifiedResidualMatches = FilterAppliedImageResiduals(
            residualPlan?.Matches ?? Array.Empty<PdfRedactionMatch>(),
            appliedImageMatches,
            options.CancellationToken)
            .Where(static match => match.RequiresRemoval)
            .ToArray();
        foreach (IGrouping<(PdfRedactionMatchKind Kind, int PageNumber), PdfRedactionMatch> group in unverifiedResidualMatches
            .GroupBy(static match => (match.Kind, match.PageNumber))) {
            options.CancellationToken.ThrowIfCancellationRequested();
            string marker = group.Key.Kind + "@page:" + group.Key.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
            issues.Add(new PdfRedactionVerificationIssue(
                "RedactionPlanResidual",
                marker,
                $"The rewritten PDF still contains {group.Count()} {group.Key.Kind} match(es) inside a reviewed redaction area on page {group.Key.PageNumber}."));
        }

        PdfRedactionSearchCriteria[] searched = PdfRedactionApplier.GetSearchCriteria(reviewedPlan);
        string extracted = searched.Any(criterion => criterion.Matches(markerReport.ExtractedText)) ? string.Empty : markerReport.ExtractedText;
        for (int index = 0; index < issues.Count; index++) {
            PdfRedactionVerificationIssue issue = issues[index];
            if (searched.Any(criterion => criterion.Matches(issue.Message) || criterion.Matches(issue.Marker)))
                issues[index] = new PdfRedactionVerificationIssue(issue.Feature, "Search", "Redaction verification found retained searched data.");
        }

        return new PdfRedactionVerificationReport(
            extracted,
            markerReport.RawPdfBytesChecked,
            markerReport.EncodedPdfStringsChecked,
            markerReport.DecodedPdfStreamsChecked,
            markerReport.CompleteStreamInspectionRequired,
            markerReport.ManagedRenderingChecked,
            markerReport.ExternalValidationResults,
            issues.AsReadOnly());
    }

    internal static IReadOnlyList<PdfRedactionMatch> FilterAppliedImageResiduals(
        IReadOnlyList<PdfRedactionMatch> residualMatches,
        IReadOnlyList<PdfRedactionMatch> appliedImageMatches,
        CancellationToken cancellationToken = default) {
        if (residualMatches.Count == 0 || appliedImageMatches.Count == 0) return residualMatches;

        var remainingProofs = appliedImageMatches
            .Where(static match => match.Kind == PdfRedactionMatchKind.ImagePlacement)
            .ToList();
        var result = new List<PdfRedactionMatch>(residualMatches.Count);
        for (int residualIndex = 0; residualIndex < residualMatches.Count; residualIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRedactionMatch residual = residualMatches[residualIndex];
            int proofIndex = remainingProofs.FindIndex(proof => SameAppliedImagePlacement(proof, residual));
            if (proofIndex >= 0) {
                remainingProofs.RemoveAt(proofIndex);
            } else {
                result.Add(residual);
            }
        }
        return result.AsReadOnly();
    }

    private static bool SameAppliedImagePlacement(PdfRedactionMatch proof, PdfRedactionMatch residual) {
        const double tolerance = 0.01D;
        if (residual.Kind != PdfRedactionMatchKind.ImagePlacement ||
            proof.PageNumber != residual.PageNumber ||
            !NearlyEqual(proof.Area.X, residual.Area.X) ||
            !NearlyEqual(proof.Area.Y, residual.Area.Y) ||
            !NearlyEqual(proof.Area.Width, residual.Area.Width) ||
            !NearlyEqual(proof.Area.Height, residual.Area.Height) ||
            !NearlyEqual(proof.X, residual.X) ||
            !NearlyEqual(proof.Y, residual.Y) ||
            !NearlyEqual(proof.Width, residual.Width) ||
            !NearlyEqual(proof.Height, residual.Height)) return false;

        PdfImagePlacement? expected = proof.ImagePlacement;
        PdfImagePlacement? actual = residual.ImagePlacement;
        return expected is not null && actual is not null &&
            expected.IsHiddenOptionalContent == actual.IsHiddenOptionalContent &&
            NearlyEqual(expected.A, actual.A) &&
            NearlyEqual(expected.B, actual.B) &&
            NearlyEqual(expected.C, actual.C) &&
            NearlyEqual(expected.D, actual.D) &&
            NearlyEqual(expected.E, actual.E) &&
            NearlyEqual(expected.F, actual.F);

        bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= tolerance;
    }

    private static bool HasResidualTextIntersection(
        PdfReadDocument document,
        IReadOnlyList<PdfRedactionArea> areas,
        CancellationToken cancellationToken) {
        for (int areaIndex = 0; areaIndex < areas.Count; areaIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRedactionArea area = areas[areaIndex];
            if (area.PageNumber < 1 || area.PageNumber > document.Pages.Count) continue;
            IReadOnlyList<PdfTextSpan> spans = area.RequiresGlyphRewrite
                ? document.Pages[area.PageNumber - 1].GetGlyphTextSpans(includeHiddenOptionalContent: true, cancellationToken: cancellationToken)
                : document.Pages[area.PageNumber - 1].GetTextSpansIncludingHiddenOptionalContent();
            for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++) {
                if ((spanIndex & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (PdfTextSpanGeometry.IntersectsAreaAtCharacterLevel(spans[spanIndex], area)) return true;
            }
        }
        return false;
    }

    /// <summary>
    /// Verifies a redacted PDF and throws when removed text remains or retained text disappears.
    /// </summary>
    public static PdfRedactionVerificationReport AssertVerified(
        byte[] redactedPdf,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        PdfRedactionVerificationReport report = Verify(redactedPdf, options, readOptions, cancellationToken: cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    /// <summary>Verifies a reviewed redaction plan and throws when any planned content class remains in its areas.</summary>
    public static PdfRedactionVerificationReport AssertAppliedPlan(
        byte[] redactedPdf,
        PdfRedactionPlan reviewedPlan,
        PdfRedactionVerificationOptions options,
        PdfLoadOptions? readOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: false, cancellationToken)!;
        PdfRedactionVerificationReport report = VerifyAppliedPlan(redactedPdf, reviewedPlan, options, readOptions, cancellationToken: cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    private static bool ContainsMarker(string text, string marker, bool matchCase) {
        if (string.IsNullOrEmpty(marker)) {
            return false;
        }

#if NETSTANDARD2_0 || NETFRAMEWORK
        return text.IndexOf(
            marker,
            matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) >= 0;
#else
        return text.Contains(
            marker,
            matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);
#endif
    }
}
