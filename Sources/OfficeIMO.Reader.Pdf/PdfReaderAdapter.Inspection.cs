using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

internal static partial class PdfReaderAdapter {
    internal static OfficeDocumentReadResult ReadDocument(PdfInspectionReadResult inspection, string sourceName,
        ReaderOptions readerOptions, ReaderPdfOptions? pdfOptions, CancellationToken token) {
        ReaderPdfOptions effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        if (effectivePdfOptions.ReadOptions?.PageSelection is not null)
            throw new ArgumentException("A loaded PDF inspection preserves its native page selection. Select pages in ReadForInspection.", nameof(pdfOptions));
        string logicalName = NormalizeLogicalSourceName(sourceName, "document.pdf");
        var source = new SourceMetadata { Path = logicalName, SourceId = BuildSourceId(logicalName) };
        SetInspectionSelections(source, inspection);
        return BuildDocumentResult(inspection.Document, source, readerOptions, effectivePdfOptions,
            preflight: null, applyPageRanges: false, token, inspection);
    }

    private static PdfInspectionReadResult? LoadInspection(PdfDocument pdf, SourceMetadata source, ReaderOptions readerOptions,
        ReaderPdfOptions pdfOptions, CancellationToken cancellationToken) {
        if (readerOptions.Inspection is null && !pdfOptions.AllowPartialPageResults) return null;
        bool collectImagePlacements = ShouldAssessLeanOcr(readerOptions, pdfOptions);
        PdfInspectionReadResult inspection = WithNativeLimits(() => pdf.ReadWithPageOutcomes(
            GetEffectiveReadOptions(readerOptions, pdfOptions), collectImagePlacements,
            recoverPageText: pdfOptions.AllowPartialPageResults, cancellationToken));
        SetInspectionSelections(source, inspection);
        source.HasLeanOcrReviewEvidence = collectImagePlacements;
        return inspection;
    }

    private static void SetInspectionSelections(SourceMetadata source, PdfInspectionReadResult inspection) =>
        source.ProjectedPageSelectionIndexes = inspection.PageOutcomes.Where(outcome => outcome.Page is not null)
            .Select(outcome => outcome.SelectionIndex).ToArray();

    // Loaded logical projections have no native inspection outcome list and retain their own ordinal.
    private static int GetPageSelectionIndex(SourceMetadata? source, int ordinal) =>
        source?.ProjectedPageSelectionIndexes is IReadOnlyList<int> indexes ? indexes[ordinal] : ordinal;

    private static IEnumerable<ReaderChunk> BuildInspectionWarningChunks(PdfInspectionReadResult? inspection,
        SourceMetadata source, bool includeWarningText) {
        if (inspection is null) yield break;
        foreach (PdfPageReadOutcome outcome in inspection.PageOutcomes) {
            if (outcome.Succeeded) continue;
            string message = GetInspectionFailureMessage(outcome);
            yield return EnrichChunk(new ReaderChunk {
                Id = "pdf-inspection-failure-" + outcome.SelectionIndex.ToString("D4", CultureInfo.InvariantCulture),
                Kind = ReaderInputKind.Pdf,
                Location = InspectionLocation(source, outcome.PageNumber, outcome.SelectionIndex),
                Text = includeWarningText ? message : string.Empty,
                Warnings = new[] { message }
            }, source, computeHashes: false);
        }
    }

    private static OfficeDocumentReadResult AddInspectionEvidence(OfficeDocumentReadResult result,
        IReadOnlyList<PdfLogicalPage> pages, PdfInspectionReadResult? inspection, ReaderOptions options,
        SourceMetadata source, CancellationToken cancellationToken) {
        if (options.Inspection is null && inspection is null) return result;
        ReaderInspectionMetadataBuilder? evidence = options.Inspection is null
            ? null : new ReaderInspectionMetadataBuilder(options, "pdf", cancellationToken);
        evidence?.Coverage("NativePageText", inspection is null ? "existing-projection" : inspection.CompletedAllSelectedPages ? "completed" : "partial",
            inspection is null ? "supplied logical pages; original source completion is not reassessed"
                : "selected source page occurrences; native text only; OCR is not performed");
        var diagnostics = result.Diagnostics.ToList();
        if (inspection is not null) {
            evidence?.Add("pdf.source.structure", "SourcePageCount", inspection.SourceInfo.PageCount.ToString(CultureInfo.InvariantCulture), "count");
            evidence?.Add("pdf.source.structure", "HeaderVersion", inspection.SourceInfo.HeaderVersion, "string");
            evidence?.Add("pdf.source.structure", "SourceFormFieldCount", inspection.SourceInfo.FormFieldCount.ToString(CultureInfo.InvariantCulture), "count");
            evidence?.Add("pdf.source.structure", "SourceFormWidgetCount", inspection.SourceInfo.FormWidgetCount.ToString(CultureInfo.InvariantCulture), "count");
            List<OfficeDocumentMetadataEntry>? pageOutcomes = evidence is null ? new(inspection.PageOutcomes.Count) : null;
            foreach (PdfPageReadOutcome outcome in inspection.PageOutcomes) {
                cancellationToken.ThrowIfCancellationRequested();
                ReaderLocation location = InspectionLocation(source, outcome.PageNumber, outcome.SelectionIndex);
                var attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["selectionIndex"] = outcome.SelectionIndex.ToString(CultureInfo.InvariantCulture)
                };
                if (outcome.MappingFailure is PdfUnsupportedTextMappingException mapping) {
                    attributes["fontResource"] = mapping.FontResource;
                    attributes["baseFont"] = mapping.BaseFont;
                    attributes["encoding"] = mapping.EncodingName;
                    attributes["hasDeclaredToUnicode"] = mapping.HasDeclaredToUnicode.ToString();
                }
                if (outcome.UnsupportedFilters.Count > 0) attributes["unsupportedFilters"] = string.Join(",", outcome.UnsupportedFilters);
                if (!outcome.Succeeded) attributes["disposition"] = outcome.Page is null ? "Skipped" : "Partial";
                if (evidence is not null) {
                    evidence.Add("pdf.page-outcome", "NativeText", outcome.Status.ToString(), "outcome", location, attributes: attributes);
                } else {
                    pageOutcomes!.Add(new OfficeDocumentMetadataEntry {
                        Id = "pdf-page-outcome-" + attributes["selectionIndex"],
                        Category = "pdf.page-outcome",
                        Name = "NativeText",
                        Value = outcome.Status.ToString(),
                        ValueType = "outcome",
                        Location = location,
                        Attributes = attributes
                    });
                }
                if (!outcome.Succeeded) {
                    diagnostics.Add(new OfficeDocumentDiagnostic {
                        Code = outcome.Status switch {
                            PdfPageReadStatus.UnmappableText => "pdf-page-unmappable-text",
                            PdfPageReadStatus.DamagedContentStream => "pdf-page-damaged-content-stream",
                            _ => "pdf-page-unsupported-content-filter"
                        },
                        Category = OfficeDocumentDiagnosticCategory.Content,
                        Severity = outcome.Page is null ? OfficeDocumentDiagnosticSeverity.Error : OfficeDocumentDiagnosticSeverity.Warning,
                        Message = GetInspectionFailureMessage(outcome),
                        IsRecoverable = true,
                        Location = location,
                        Attributes = attributes
                    });
                }
                if (evidence is not null && (!outcome.Succeeded || options.Projection == ReaderProjection.TextAndMetadata)) {
                    AddSourcePageStructure(evidence, inspection.SourceInfo.Pages[outcome.PageNumber - 1], location);
                }
            }
            if (pageOutcomes is not null) {
                result.Metadata = result.Metadata.Concat(pageOutcomes).ToArray();
            }
            foreach (PdfRepairDiagnostic repair in inspection.RepairReport.Diagnostics) {
                cancellationToken.ThrowIfCancellationRequested();
                string? objectId = repair.ObjectNumber?.ToString(CultureInfo.InvariantCulture);
                evidence?.Add("pdf.repair", repair.Code, repair.Message, "repair", sourceObjectId: objectId,
                    attributes: new Dictionary<string, string>(StringComparer.Ordinal) { ["disposition"] = repair.Disposition.ToString() });
                diagnostics.Add(new OfficeDocumentDiagnostic {
                    Code = "pdf-repair-" + repair.Code,
                    Severity = OfficeDocumentDiagnosticSeverity.Warning,
                    Message = repair.Message,
                    Attributes = new Dictionary<string, string>(StringComparer.Ordinal) { ["disposition"] = repair.Disposition.ToString() }
                });
            }
        }
        if (evidence is null) {
            result.Diagnostics = diagnostics.AsReadOnly();
            return result;
        }
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            IReadOnlyList<PdfTextSpan> runs = page.Analysis.DecodedRuns;
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfTextSpan run = runs[runIndex];
                PdfTextDecodingEvidence decoding = run.DecodingEvidence;
                var attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["source"] = decoding.Source.ToString(),
                    ["selectionIndex"] = selectionIndex.ToString(CultureInfo.InvariantCulture),
                    ["coordinateSpace"] = "pdf-user-space",
                    ["fontResource"] = run.FontResource,
                    ["usedFallback"] = decoding.UsedFallback.ToString(),
                    ["unmappedCodeBytes"] = decoding.UnmappedCodeBytes.ToString(CultureInfo.InvariantCulture),
                    ["hasDeclaredToUnicode"] = decoding.HasDeclaredToUnicode.ToString(),
                    ["usesDifferences"] = decoding.UsesDifferences.ToString(),
                    ["x"] = OfficeIMO.OfficeRoundTripNumberText.Format(run.X, CultureInfo.InvariantCulture),
                    ["y"] = OfficeIMO.OfficeRoundTripNumberText.Format(run.Y, CultureInfo.InvariantCulture)
                };
                if (decoding.EncodingName is not null) attributes["encoding"] = decoding.EncodingName;
                if (decoding.UnderlyingSource is PdfTextDecodingSource underlying) attributes["underlyingSource"] = underlying.ToString();
                evidence.Add("pdf.text-decoding", "NativeRun", run.Text, "decoded-text",
                    new ReaderLocation { Path = source.Path, Page = page.PageNumber, SourceBlockIndex = runIndex, SourceBlockKind = "text-run" },
                    run.ContentStreamObjectNumber?.ToString(CultureInfo.InvariantCulture), attributes);
                if (decoding.UsedFallback) {
                    diagnostics.Add(new OfficeDocumentDiagnostic {
                        Code = "pdf-text-decoding-fallback",
                        Severity = OfficeDocumentDiagnosticSeverity.Warning,
                        Message = "Native PDF text includes characters emitted through a fallback mapping. Inspect the located decoding evidence.",
                        Location = new ReaderLocation { Path = source.Path, Page = page.PageNumber, SourceBlockIndex = runIndex, SourceBlockKind = "text-run" },
                        Attributes = attributes
                    });
                }
            }
        }
        result.Diagnostics = diagnostics.AsReadOnly();
        return evidence.Complete(result);
    }

    private static void AddSourcePageStructure(ReaderInspectionMetadataBuilder evidence, PdfPageInfo page,
        ReaderLocation location) {
        evidence.Add("pdf.source.page", "Geometry", "retained", "source-structure", location,
            attributes: new Dictionary<string, string>(StringComparer.Ordinal) {
                ["width"] = OfficeIMO.OfficeRoundTripNumberText.Format(page.Width, CultureInfo.InvariantCulture),
                ["height"] = OfficeIMO.OfficeRoundTripNumberText.Format(page.Height, CultureInfo.InvariantCulture),
                ["rotation"] = page.RotationDegrees.ToString(CultureInfo.InvariantCulture)
            });
        foreach (PdfLinkAnnotation link in page.LinkAnnotations) {
            evidence.Add("pdf.source.link", "Target", link.Uri ?? link.DestinationName ?? link.NamedAction ?? link.RemoteFile,
                "inert-link", location, attributes: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["destinationName"] = link.DestinationName ?? string.Empty,
                    ["destinationPage"] = link.DestinationPageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                    ["namedAction"] = link.NamedAction ?? string.Empty,
                    ["remoteFile"] = link.RemoteFile ?? string.Empty,
                    ["remoteDestinationName"] = link.RemoteDestinationName ?? string.Empty,
                    ["remoteDestinationPage"] = link.RemoteDestinationPageNumber?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                    ["x1"] = OfficeIMO.OfficeRoundTripNumberText.Format(link.X1, CultureInfo.InvariantCulture),
                    ["y1"] = OfficeIMO.OfficeRoundTripNumberText.Format(link.Y1, CultureInfo.InvariantCulture),
                    ["x2"] = OfficeIMO.OfficeRoundTripNumberText.Format(link.X2, CultureInfo.InvariantCulture),
                    ["y2"] = OfficeIMO.OfficeRoundTripNumberText.Format(link.Y2, CultureInfo.InvariantCulture)
                });
        }
        foreach (PdfAnnotation annotation in page.Annotations) {
            evidence.Add("pdf.source.annotation", annotation.Subtype, annotation.Contents, "annotation", location,
                annotation.ObjectNumber?.ToString(CultureInfo.InvariantCulture),
                new Dictionary<string, string>(StringComparer.Ordinal) { ["actionType"] = annotation.ActionType ?? string.Empty });
        }
        foreach (PdfFormWidget widget in page.FormWidgets) {
            evidence.Add("pdf.source.form-widget", "Field", widget.FieldName, "form-descriptor", location,
                widget.ObjectNumber?.ToString(CultureInfo.InvariantCulture));
        }
        foreach (PdfPageAction action in page.PageActions) {
            evidence.Add("pdf.source.page-action", action.TriggerName, action.ActionType, "inert-action", location,
                attributes: new Dictionary<string, string>(StringComparer.Ordinal) { ["path"] = action.ActionPath, ["uri"] = action.Uri ?? string.Empty });
        }
    }

    private static ReaderLocation InspectionLocation(SourceMetadata source, int pageNumber, int selectionIndex) => new ReaderLocation {
        Path = source.Path, Page = pageNumber, SourceBlockIndex = selectionIndex,
        SourceBlockKind = "page-outcome", BlockAnchor = "page-" + pageNumber.ToString(CultureInfo.InvariantCulture)
            + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture)
    };

    private static string GetInspectionFailureMessage(PdfPageReadOutcome outcome) =>
        "PDF source page " + outcome.PageNumber.ToString(CultureInfo.InvariantCulture) +
        (outcome.Page is null ? " was not read: " : " was partially read: ") +
        (outcome.Status == PdfPageReadStatus.DamagedContentStream
            ? "a page content stream failed to decode"
            : outcome.MappingFailure?.Message ?? "unsupported content-stream filters " + string.Join(", ", outcome.UnsupportedFilters)) + ".";
}
