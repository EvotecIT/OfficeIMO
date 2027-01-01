using OfficeIMO.Drawing;
using OfficeIMO.Ocr;

namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrExecutionExtensions {
    private static List<CandidateJob> BuildJobs(
        OfficeDocumentReadResult document,
        IReadOnlyList<OfficeDocumentOcrCandidate> candidates,
        IReadOnlyList<OfficeDocumentAsset> assets,
        OcrEngineCapabilities capabilities,
        string engineId,
        ExecutionOptionsSnapshot options,
        ExecutionBudget budget,
        List<OfficeDocumentDiagnostic> diagnostics, CancellationToken cancellationToken) {
        var jobs = new List<CandidateJob>(Math.Min(candidates.Count, Math.Max(0, options.MaxCandidates - budget.SelectedCandidates)));
        int selectedCount = Math.Min(candidates.Count, options.MaxCandidates - budget.SelectedCandidates);
        if (candidates.Count > selectedCount) {
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Limit,
                Code = "ocr-candidate-limit",
                Message = "OCR candidates were limited to MaxCandidates (" + options.MaxCandidates + "). " + (candidates.Count - selectedCount) +
                    " candidate(s) of this document were not recognized. Raise MaxCandidates in the OCR execution options to include them.",
                Source = engineId,
                IsRecoverable = true,
                Location = document.Source == null ? null : new ReaderLocation { Path = document.Source.Path },
                Attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["candidateCount"] = candidates.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["selectedCount"] = selectedCount.ToString(System.Globalization.CultureInfo.InvariantCulture)
                }
            });
        }

        budget.SelectedCandidates += selectedCount;
        var assetsById = new Dictionary<string, OfficeDocumentAsset>(StringComparer.Ordinal);
        foreach (OfficeDocumentAsset asset in assets) {
            if (asset.Id != null && !assetsById.ContainsKey(asset.Id)) assetsById.Add(asset.Id, asset);
        }
        for (int index = 0; index < selectedCount; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDocumentOcrCandidate candidate = candidates[index];
            OfficeDocumentAsset? asset = ResolveAsset(candidate, assets, assetsById, out string? resolutionCode);
            if (asset == null) {
                diagnostics.Add(BuildDiagnostic(
                    candidate,
                    null,
                    engineId,
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDocumentDiagnosticCategory.Ocr,
                    resolutionCode ?? "ocr-asset-missing",
                    resolutionCode == "ocr-asset-ambiguous"
                        ? "The OCR candidate does not identify one unambiguous source asset."
                        : "The OCR candidate's source asset was not found.",
                    true));
                continue;
            }

            byte[]? sourcePayload = asset.PayloadBytes;
            if (sourcePayload == null || sourcePayload.Length == 0) {
                diagnostics.Add(BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Ocr,
                    "ocr-asset-payload-missing", "The OCR source asset has no materialized payload bytes.", true));
                continue;
            }
            // Photographs and scans that were stored in JPEG 2000 take many times the space in PNG. JPEG brings them back below the limit.
            bool shrink = sourcePayload.LongLength > options.MaxInputBytesPerCandidate;
            if (shrink && (!capabilities.SupportsMediaType("image/jpeg") || !OfficeImageReader.TryIdentifyByContent(sourcePayload, null, out _))) {
                diagnostics.Add(BuildInputLimitDiagnostic());
                continue;
            }
            if (!shrink && sourcePayload.LongLength > options.MaxTotalInputBytes - budget.ReservedInputBytes) {
                diagnostics.Add(BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                    "ocr-total-input-limit", "The OCR source asset was skipped because MaxTotalInputBytes (" + options.MaxTotalInputBytes + ") was reached.", true,
                    BuildLimitAttributes(budget.ReservedInputBytes + sourcePayload.LongLength, options.MaxTotalInputBytes)));
                continue;
            }
            bool convert = !capabilities.SupportsMediaType(asset.MediaType);
            if (convert && !capabilities.SupportsMediaType("image/png")) {
                diagnostics.Add(BuildMediaTypeDiagnostic());
                continue;
            }
            if (options.RequirePayloadHashMatch && !string.IsNullOrWhiteSpace(asset.PayloadHash) && !asset.PayloadHashMatches(out string? actualHash)) {
                diagnostics.Add(BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Error, OfficeDocumentDiagnosticCategory.Input,
                    "ocr-payload-hash-mismatch", "The OCR source asset payload does not match its declared hash.", false,
                    new Dictionary<string, string>(StringComparer.Ordinal) { ["actualHash"] = actualHash ?? string.Empty }));
                continue;
            }

            ReaderRecognitionImage? prepared = null;
            if (ReaderRecognitionImage.HidesPixels(asset.Crop, asset.Width, asset.Height)) {
                // The whole image could add text that the document hides.
                if (capabilities.SupportsMediaType("image/png")) prepared = ReaderRecognitionImage.TryCrop(sourcePayload, asset.Crop, cancellationToken);
                if (prepared == null) {
                    diagnostics.Add(BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Ocr,
                        "ocr-visible-part-unavailable", "The document shows only a part of the image, which could not be cut out for recognition.", true));
                    continue;
                }
            } else {
                // A page turns its scans as a whole, and a photo on its own tells how it is seen.
                OfficeImageOrientation orientation = candidate.ShownOrientation ??
                    (asset.UsesRecordedOrientation ? ReaderRecognitionImage.ReadRecordedOrientation(sourcePayload, cancellationToken) : OfficeImageOrientation.Normal);
                prepared = ReaderRecognitionImage.TryPrepare(sourcePayload, orientation,
                    shrink ? OfficeImageExportFormat.Jpeg : convert ? OfficeImageExportFormat.Png : null, cancellationToken);
                if (prepared == null && (shrink || convert)) {
                    diagnostics.Add(shrink ? BuildInputLimitDiagnostic() : BuildMediaTypeDiagnostic());
                    continue;
                }
                if (prepared != null && !capabilities.SupportsMediaType(prepared.MediaType)) prepared = null;
            }
            // An unchanged picture is copied only when its call starts, so a long scan is not held in memory twice.
            byte[] payload = prepared?.Payload ?? sourcePayload;
            long limit = Math.Min(options.MaxInputBytesPerCandidate, options.MaxTotalInputBytes - budget.ReservedInputBytes);
            if (payload.LongLength > limit) {
                bool single = payload.LongLength > options.MaxInputBytesPerCandidate;
                diagnostics.Add(BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                    single ? "ocr-input-limit" : "ocr-total-input-limit", "The image prepared for recognition exceeds " +
                    (single ? "MaxInputBytesPerCandidate." : "what is left of MaxTotalInputBytes."), true, BuildLimitAttributes(payload.LongLength, limit)));
                continue;
            }
            jobs.Add(new CandidateJob(index, candidate, asset, payload, prepared));
            budget.ReservedInputBytes += payload.LongLength;

            OfficeDocumentDiagnostic BuildInputLimitDiagnostic() => BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning,
                OfficeDocumentDiagnosticCategory.Limit, "ocr-input-limit", "The OCR source asset exceeds MaxInputBytesPerCandidate.", true,
                BuildLimitAttributes(sourcePayload.LongLength, options.MaxInputBytesPerCandidate));

            OfficeDocumentDiagnostic BuildMediaTypeDiagnostic() => BuildDiagnostic(candidate, asset, engineId, OfficeDiagnosticSeverity.Warning,
                OfficeDocumentDiagnosticCategory.Ocr, "ocr-media-type-unsupported", "The OCR engine does not advertise support for media type '" +
                (string.IsNullOrWhiteSpace(asset.MediaType) ? "(unknown)" : asset.MediaType) + "'.", true);
        }
        return jobs;
    }

    /// <summary>Reports where text was found in the stored image instead of the prepared one. Points of a picture with a place on a
    /// page are those of the page, which shows the prepared picture there.</summary>
    private static void MapSpansToSource(OcrResult result, ReaderRecognitionImage prepared, bool hasPlaceOnPage) {
        foreach (OcrTextSpan span in result.Spans ?? Array.Empty<OcrTextSpan>()) {
            if (span.Region is not OcrRegion region || span.CoordinateUnit == OcrCoordinateUnit.Points && hasPlaceOnPage) continue;
            (double x, double y, double width, double height) = span.CoordinateUnit == OcrCoordinateUnit.Points
                ? prepared.PointsToSource(region.X, region.Y, region.Width, region.Height)
                : prepared.ToSource(region.X, region.Y, region.Width, region.Height, span.CoordinateUnit == OcrCoordinateUnit.Normalized);
            span.Region = new OcrRegion { X = x, Y = y, Width = width, Height = height };
        }
    }

    private static OfficeDocumentAsset? ResolveAsset(
        OfficeDocumentOcrCandidate candidate,
        IReadOnlyList<OfficeDocumentAsset> assets,
        Dictionary<string, OfficeDocumentAsset> assetsById,
        out string? resolutionCode) {
        resolutionCode = null;
        if (!string.IsNullOrWhiteSpace(candidate.AssetId)) {
            assetsById.TryGetValue(candidate.AssetId!, out OfficeDocumentAsset? exact);
            if (exact == null) resolutionCode = "ocr-asset-missing";
            if (exact != null && IsAmbiguousMultiImagePage(candidate)) {
                resolutionCode = "ocr-asset-ambiguous";
                return null;
            }
            return exact;
        }

        OfficeDocumentAsset[] matches = assets
            .Where(static asset => string.Equals(asset.Kind, "image", StringComparison.OrdinalIgnoreCase))
            .Where(asset => IsSameContainer(candidate.Location, asset.Location))
            .Take(2)
            .ToArray();
        if (matches.Length == 1) return matches[0];
        resolutionCode = matches.Length == 0 ? "ocr-asset-missing" : "ocr-asset-ambiguous";
        return null;
    }

    private static bool IsAmbiguousMultiImagePage(OfficeDocumentOcrCandidate candidate) {
        return candidate.ImageCount.GetValueOrDefault() > 1
            && string.Equals(candidate.Kind, "page", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsSameContainer(ReaderLocation candidate, ReaderLocation asset) {
        if (candidate.PageNumber.HasValue) return candidate.PageNumber == asset.PageNumber;
        if (candidate.Slide.HasValue) return candidate.Slide == asset.Slide;
        if (!string.IsNullOrWhiteSpace(candidate.Sheet)) return string.Equals(candidate.Sheet, asset.Sheet, StringComparison.Ordinal);
        if (!string.IsNullOrWhiteSpace(candidate.A1Range)) return string.Equals(candidate.A1Range, asset.A1Range, StringComparison.Ordinal);
        return string.Equals(candidate.Path, asset.Path, StringComparison.Ordinal);
    }

    private static void NormalizeEngineResult(
        OcrResult result,
        string engineId,
        ExecutionOptionsSnapshot options,
        ExecutionBudget budget,
        OfficeDocumentOcrCandidate candidate,
        List<OfficeDocumentDiagnostic> executionDiagnostics, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<OcrTextSpan> returnedSpans = result.Spans ?? Array.Empty<OcrTextSpan>();
        int spanLimit = Math.Min(returnedSpans.Count, Math.Min(options.MaxSpansPerCandidate, budget.RemainingSpans));
        var boundedSpans = new List<OcrTextSpan>(spanLimit);
        for (int index = 0; index < spanLimit; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OcrTextSpan? span = returnedSpans[index];
            if (span != null) boundedSpans.Add(span);
        }
        OcrTextSpan[] spans = boundedSpans
            .OrderBy(static span => span.Sequence)
            .ThenBy(static span => span.Level)
            .ToArray();
        bool truncatedRecognizedText = false;
        int maximumRecognizedCharacters = Math.Min(options.MaxRecognizedCharactersPerCandidate, budget.RemainingCharacters);
        int remainingRecognizedCharacters = maximumRecognizedCharacters;
        result.Text = ConsumeRequiredText(result.Text, ref remainingRecognizedCharacters, ref truncatedRecognizedText);
        if (result.Text.Length == 0) {
            remainingRecognizedCharacters = maximumRecognizedCharacters;
            result.Text = ConsumeRequiredText(ReadSpans(spans, maximumRecognizedCharacters), ref remainingRecognizedCharacters, ref truncatedRecognizedText);
        }
        if (truncatedRecognizedText) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-text-limit", "OCR recognized text was truncated at a per-candidate or total character limit.", true));
        }
        bool truncatedResultMetadata = false;
        int remainingResultMetadataCharacters = options.MaxResultMetadataCharactersPerCandidate;
        result.Provider = ConsumeOptionalText(result.Provider, ref remainingResultMetadataCharacters, ref truncatedResultMetadata);
        if (result.Provider == null) {
            result.Provider = ConsumeOptionalText(engineId, ref remainingResultMetadataCharacters, ref truncatedResultMetadata);
        }
        result.Model = ConsumeOptionalText(result.Model, ref remainingResultMetadataCharacters, ref truncatedResultMetadata);
        result.Language = ConsumeOptionalText(result.Language, ref remainingResultMetadataCharacters, ref truncatedResultMetadata);
        if (result.Language == null) {
            result.Language = ConsumeOptionalText(options.Language, ref remainingResultMetadataCharacters, ref truncatedResultMetadata);
        }
        if (truncatedResultMetadata) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-result-metadata-limit", "OCR result metadata was truncated at MaxResultMetadataCharactersPerCandidate.", true));
        }
        bool adjustedConfidence = false;
        bool discardedHierarchyId = false;
        result.Confidence = NormalizeConfidence(result.Confidence, ref adjustedConfidence);
        if (result.OmittedSpanCount > 0 || returnedSpans.Count > spanLimit) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-span-limit", "OCR detailed spans were truncated at a per-candidate or total span limit.", true));
        }
        bool truncatedSpanCharacters = false;
        int remainingSpanCharacters = Math.Min(options.MaxSpanCharactersPerCandidate, budget.RemainingSpanCharacters);
        for (int index = 0; index < spans.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OcrTextSpan span = spans[index];
            span.Sequence = index;
            span.Text = ConsumeRequiredText(span.Text, ref remainingSpanCharacters, ref truncatedSpanCharacters);
            span.Language = ConsumeOptionalText(span.Language, ref remainingSpanCharacters, ref truncatedSpanCharacters);
            if (span.Language == null) {
                span.Language = ConsumeOptionalText(result.Language, ref remainingSpanCharacters, ref truncatedSpanCharacters);
            }
            span.BlockId = ConsumeOptionalText(
                NormalizeHierarchyId(span.BlockId, ref discardedHierarchyId),
                ref remainingSpanCharacters,
                ref truncatedSpanCharacters);
            span.ParagraphId = ConsumeOptionalText(
                NormalizeHierarchyId(span.ParagraphId, ref discardedHierarchyId),
                ref remainingSpanCharacters,
                ref truncatedSpanCharacters);
            span.LineId = ConsumeOptionalText(
                NormalizeHierarchyId(span.LineId, ref discardedHierarchyId),
                ref remainingSpanCharacters,
                ref truncatedSpanCharacters);
            span.Confidence = NormalizeConfidence(span.Confidence, ref adjustedConfidence);
        }
        result.Spans = spans;
        if (truncatedSpanCharacters) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-span-text-limit", "OCR span text and metadata were truncated at a per-candidate or total character limit.", true));
        }
        if (adjustedConfidence) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Ocr,
                "ocr-confidence-out-of-range", "One or more OCR confidence values were invalid and removed; they are not usable as quality evidence.", true));
        }
        if (discardedHierarchyId) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Ocr,
                "ocr-hierarchy-id-limit", "One or more OCR hierarchy identifiers exceeded 256 characters and were discarded.", true));
        }

        IReadOnlyList<OcrDiagnostic> returnedDiagnostics = result.Diagnostics ?? Array.Empty<OcrDiagnostic>();
        int diagnosticLimit = Math.Min(returnedDiagnostics.Count, options.MaxProviderDiagnosticsPerCandidate);
        var providerDiagnostics = new List<OcrDiagnostic>(diagnosticLimit);
        int remainingDiagnosticCharacters = options.MaxProviderDiagnosticCharactersPerCandidate;
        int remainingDiagnosticAttributes = options.MaxProviderDiagnosticAttributesPerCandidate;
        int remainingDiagnosticAttributeCharacters = options.MaxProviderDiagnosticAttributeCharactersPerCandidate;
        bool truncatedDiagnosticCharacters = false;
        bool truncatedDiagnosticAttributes = false;
        bool truncatedDiagnosticAttributeCharacters = false;
        for (int index = 0; index < diagnosticLimit; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OcrDiagnostic? diagnostic = returnedDiagnostics[index];
            if (diagnostic == null) continue;
            providerDiagnostics.Add(SanitizeProviderDiagnostic(
                diagnostic,
                engineId,
                ref remainingDiagnosticCharacters,
                ref remainingDiagnosticAttributes,
                ref remainingDiagnosticAttributeCharacters,
                ref truncatedDiagnosticCharacters,
                ref truncatedDiagnosticAttributes,
                ref truncatedDiagnosticAttributeCharacters));
        }
        result.Diagnostics = providerDiagnostics.ToArray();
        if (result.OmittedDiagnosticCount > 0 || returnedDiagnostics.Count > options.MaxProviderDiagnosticsPerCandidate) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-provider-diagnostic-limit", "OCR provider diagnostics were truncated at MaxProviderDiagnosticsPerCandidate.", true));
        }
        if (truncatedDiagnosticCharacters) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-provider-diagnostic-text-limit", "OCR provider diagnostic text was truncated at MaxProviderDiagnosticCharactersPerCandidate.", true));
        }
        if (truncatedDiagnosticAttributes) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-provider-diagnostic-attribute-limit", "OCR provider diagnostic attributes were truncated at MaxProviderDiagnosticAttributesPerCandidate.", true));
        }
        if (truncatedDiagnosticAttributeCharacters) {
            executionDiagnostics.Add(BuildDiagnostic(candidate, null, engineId, OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                "ocr-provider-diagnostic-attribute-text-limit", "OCR provider diagnostic attribute text was truncated at MaxProviderDiagnosticAttributeCharactersPerCandidate.", true));
        }
    }

    /// <summary>
    /// Builds the text of an engine that returned only the parts it found: from the lines, or else from the words or characters
    /// with a line break where the line changes. It stops once the text is longer than <paramref name="maximumCharacters"/>.
    /// </summary>
    private static string ReadSpans(OcrTextSpan[] spans, int maximumCharacters) {
        OcrTextSpan[] texts = spans.Where(static span => !string.IsNullOrWhiteSpace(span.Text)).ToArray();
        if (texts.Length == 0) return string.Empty;
        OcrTextSpanLevel level = texts.Min(static span => span.Level);
        var builder = new System.Text.StringBuilder();
        OcrTextSpan? previous = null;
        foreach (OcrTextSpan span in texts) {
            if (span.Level != level) continue;
            if (builder.Length > maximumCharacters) break;
            if (previous != null) {
                if (level == OcrTextSpanLevel.Line || span.LineId != previous.LineId || span.ParagraphId != previous.ParagraphId || span.BlockId != previous.BlockId) builder.Append('\n');
                else if (level == OcrTextSpanLevel.Word) builder.Append(' ');
            }
            builder.Append(span.Text);
            previous = span;
        }
        return builder.ToString();
    }

    private static OcrDiagnostic SanitizeProviderDiagnostic(
        OcrDiagnostic diagnostic,
        string engineId,
        ref int remainingDiagnosticCharacters,
        ref int remainingDiagnosticAttributes,
        ref int remainingDiagnosticAttributeCharacters,
        ref bool truncatedDiagnosticCharacters,
        ref bool truncatedDiagnosticAttributes,
        ref bool truncatedDiagnosticAttributeCharacters) {
        var attributes = new Dictionary<string, string>(StringComparer.Ordinal);
        if (diagnostic.OmittedAttributeCount > 0) truncatedDiagnosticAttributes = true;
        if (diagnostic.Attributes != null) {
            int inspectedAttributes = 0;
            foreach (KeyValuePair<string, string> attribute in diagnostic.Attributes) {
                if (remainingDiagnosticAttributes <= 0) {
                    truncatedDiagnosticAttributes = true;
                    break;
                }
                if (remainingDiagnosticAttributeCharacters <= 0) {
                    truncatedDiagnosticAttributeCharacters = true;
                    break;
                }

                inspectedAttributes++;
                string key = ConsumeRequiredText(attribute.Key, ref remainingDiagnosticAttributeCharacters, ref truncatedDiagnosticAttributeCharacters);
                string value = ConsumeRequiredText(attribute.Value, ref remainingDiagnosticAttributeCharacters, ref truncatedDiagnosticAttributeCharacters);
                remainingDiagnosticAttributes--;
                if (!attributes.ContainsKey(key)) attributes.Add(key, value);
            }
            if (diagnostic.Attributes.Count > inspectedAttributes && remainingDiagnosticAttributes <= 0) {
                truncatedDiagnosticAttributes = true;
            }
        }

        string code = ConsumeRequiredText(diagnostic.Code, ref remainingDiagnosticCharacters, ref truncatedDiagnosticCharacters);
        string message = ConsumeRequiredText(diagnostic.Message, ref remainingDiagnosticCharacters, ref truncatedDiagnosticCharacters);
        string? source = ConsumeOptionalText(
            diagnostic.Source,
            ref remainingDiagnosticCharacters,
            ref truncatedDiagnosticCharacters);
        if (source == null) {
            source = ConsumeOptionalText(engineId, ref remainingDiagnosticCharacters, ref truncatedDiagnosticCharacters);
        }
        return new OcrDiagnostic {
            Severity = diagnostic.Severity,
            Code = code,
            Message = message,
            Source = source,
            IsRecoverable = diagnostic.IsRecoverable,
            Attributes = attributes
        };
    }

    private static OfficeDocumentDiagnostic MapProviderDiagnostic(
        OcrDiagnostic diagnostic,
        string engineId,
        OfficeDocumentOcrCandidate candidate) => new OfficeDocumentDiagnostic {
            Severity = diagnostic.Severity switch {
                OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            },
            Category = OfficeDocumentDiagnosticCategory.Ocr,
            Code = diagnostic.Code ?? string.Empty,
            Message = diagnostic.Message ?? string.Empty,
            Source = string.IsNullOrWhiteSpace(diagnostic.Source) ? engineId : diagnostic.Source,
            IsRecoverable = diagnostic.IsRecoverable,
            Location = candidate.Location,
            Attributes = diagnostic.Attributes == null
                ? new Dictionary<string, string>(StringComparer.Ordinal)
                : diagnostic.Attributes.ToDictionary(static pair => pair.Key, static pair => pair.Value, StringComparer.Ordinal)
        };

    private static OcrRegion? ToOcrRegion(OfficeDocumentRegion? region) => region == null
        ? null
        : new OcrRegion {
            X = region.X,
            Y = region.Y,
            Width = region.Width,
            Height = region.Height
        };

    private static string? NormalizeHierarchyId(string? value, ref bool discarded) {
        if (string.IsNullOrEmpty(value)) return null;
        string raw = value!;
        if (raw.Length > 256) {
            discarded = true;
            return null;
        }
        string normalized = raw.Trim();
        return normalized.Length == 0 ? null : normalized;
    }

    private static string ConsumeRequiredText(string? value, ref int remainingCharacters, ref bool truncated) {
        return ConsumeOptionalText(value, ref remainingCharacters, ref truncated) ?? string.Empty;
    }

    private static string? ConsumeOptionalText(string? value, ref int remainingCharacters, ref bool truncated) {
        if (string.IsNullOrEmpty(value)) return null;
        string raw = value!;
        if (remainingCharacters <= 0) {
            truncated = true;
            return null;
        }

        int consumedCharacters = Math.Min(raw.Length, remainingCharacters);
        if (raw.Length > remainingCharacters) truncated = true;
        string bounded = consumedCharacters == raw.Length
            ? raw
            : TruncateText(raw, consumedCharacters);
        remainingCharacters -= consumedCharacters;
        string normalized = OfficeDocumentOcrEnrichmentExtensions.KeepTextCharacters(bounded).Trim();
        return normalized.Length == 0 ? null : normalized;
    }

    private static double? NormalizeConfidence(double? value, ref bool adjusted) {
        if (!value.HasValue) return null;
        if (double.IsNaN(value.Value) || double.IsInfinity(value.Value)) {
            adjusted = true;
            return null;
        }
        if (value.Value >= 0D && value.Value <= 1D) return value;
        adjusted = true;
        return null;
    }

    private static string TruncateText(string value, int maxCharacters) {
        int length = maxCharacters;
        if (length > 0 && length < value.Length && char.IsHighSurrogate(value[length - 1]) && char.IsLowSurrogate(value[length])) length--;
        return value.Substring(0, length);
    }

    private static Dictionary<string, string> BuildLimitAttributes(long actual, long limit) {
        return new Dictionary<string, string>(StringComparer.Ordinal) {
            ["actualBytes"] = actual.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["limitBytes"] = limit.ToString(System.Globalization.CultureInfo.InvariantCulture)
        };
    }

    private static OfficeDocumentDiagnostic BuildDiagnostic(
        OfficeDocumentOcrCandidate candidate,
        OfficeDocumentAsset? asset,
        string source,
        OfficeDiagnosticSeverity severity,
        OfficeDocumentDiagnosticCategory category,
        string code,
        string message,
        bool recoverable,
        IReadOnlyDictionary<string, string>? attributes = null) {
        var details = attributes == null
            ? new Dictionary<string, string>(StringComparer.Ordinal)
            : attributes.ToDictionary(static pair => pair.Key, static pair => pair.Value, StringComparer.Ordinal);
        details["candidateId"] = candidate.Id;
        if (asset != null) details["assetId"] = asset.Id;
        return new OfficeDocumentDiagnostic {
            Severity = severity,
            Category = category,
            Code = code,
            Message = message,
            Source = source,
            IsRecoverable = recoverable,
            Location = candidate.Location,
            Attributes = details
        };
    }
}
