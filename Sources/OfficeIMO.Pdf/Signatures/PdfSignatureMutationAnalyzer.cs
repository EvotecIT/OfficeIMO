namespace OfficeIMO.Pdf;

/// <summary>Compares signature coverage, revision state, and structural permissions before and after a PDF mutation.</summary>
internal static class PdfSignatureMutationAnalyzer {
    /// <summary>Builds a before/after signature preservation report for a requested mutation.</summary>
    public static PdfSignatureMutationReport Analyze(
        byte[] before,
        byte[] after,
        PdfMutationOperation operation,
        IEnumerable<string>? fieldNames = null,
        PdfLoadOptions? readOptions = null,
        PdfLoadOptions? afterReadOptions = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        PdfMutationPlan? plan = null,
        PdfReadDocument? beforeDocument = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(before, nameof(before));
        Guard.NotNull(after, nameof(after));

        cancellationToken.ThrowIfCancellationRequested();
        int[] beforeRevisionEnds = FindRevisionEnds(before, cancellationToken);
        int[] afterRevisionEnds = FindRevisionEnds(after, cancellationToken);
        plan ??= PdfMutationPlanner.Plan(before, operation, readOptions, fieldNames, executionPreference, cancellationToken: cancellationToken);
        PdfSignatureValidationReport beforeValidation = PdfSignatureValidator.Validate(before, readOptions, ref beforeDocument, cancellationToken);
        PdfLoadOptions effectiveAfterReadOptions = afterReadOptions ?? PdfLoadOptions.ForGeneratedOutput(
            readOptions,
            before,
            after,
            new PdfGeneratedOutputGrowth(additionalRevisions: Math.Max(0, afterRevisionEnds.Length - beforeRevisionEnds.Length)));
        PdfReadDocument? afterDocument = null;
        PdfSignatureValidationReport afterValidation = PdfSignatureValidator.Validate(after, effectiveAfterReadOptions, ref afterDocument, cancellationToken);
        Dictionary<int, PdfIndirectObject> beforeObjects = new PdfRewriteMarkerSource(before, readOptions, beforeDocument).Parse(cancellationToken).Map;
        Dictionary<int, PdfIndirectObject> afterObjects = new PdfRewriteMarkerSource(after, effectiveAfterReadOptions, afterDocument).Parse(cancellationToken).Map;
        bool prefixPreserved = HasExactPrefix(after, before, cancellationToken);
        bool revisionChainExtended = HasExtendedRevisionChain(beforeValidation.Security, afterValidation.Security) ||
            !PdfSyntax.HasIntactXrefChain(before, beforeObjects, cancellationToken) && ContinuesRebuiltIndex(beforeValidation.Security, afterValidation.Security);
        PdfSignatureMutationPermissionStatus permission = GetPermissionStatus(plan, beforeValidation.HasSignatures);
        var results = new List<PdfSignatureMutationResult>(beforeValidation.Signatures.Count);

        for (int i = 0; i < beforeValidation.Signatures.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfSignatureValidationResult beforeSignature = beforeValidation.Signatures[i];
            PdfSignatureValidationResult? afterSignature = FindMatchingSignature(afterValidation.Signatures, beforeSignature.Signature);
            long? beforeSignedLength = GetSignedLength(beforeSignature.Signature);
            long? afterSignedLength = afterSignature is null ? null : GetSignedLength(afterSignature.Signature);
            int[] coveredBefore = GetCoveredRevisions(beforeRevisionEnds, beforeSignedLength);
            int[] coveredAfter = GetCoveredRevisions(afterRevisionEnds, afterSignedLength);
            bool byteRangePreserved = afterSignature is not null &&
                beforeSignature.Signature.ByteRangeValues.SequenceEqual(afterSignature.Signature.ByteRangeValues);
            bool activeDefinitionPreserved = afterSignature is not null &&
                HasEquivalentActiveSignatureDefinition(
                    beforeSignature.Signature,
                    afterSignature.Signature,
                    beforeObjects,
                    afterObjects);

            results.Add(new PdfSignatureMutationResult(
                beforeSignature,
                afterSignature,
                coveredBefore.Length == 0 ? null : coveredBefore[coveredBefore.Length - 1],
                coveredAfter.Length == 0 ? null : coveredAfter[coveredAfter.Length - 1],
                Array.AsReadOnly(coveredBefore),
                Array.AsReadOnly(coveredAfter),
                prefixPreserved,
                byteRangePreserved,
                activeDefinitionPreserved,
                HasLaterRevisions(beforeSignature, coveredBefore, beforeValidation.Security),
                afterSignature is not null && HasLaterRevisions(afterSignature, coveredAfter, afterValidation.Security),
                permission));
        }

        IReadOnlyList<string> diagnostics = BuildDiagnostics(plan, beforeValidation, prefixPreserved, revisionChainExtended, results);
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfSignatureMutationReport(
            plan,
            beforeValidation,
            afterValidation,
            prefixPreserved,
            revisionChainExtended,
            results.AsReadOnly(),
            diagnostics);
    }

    private static PdfSignatureMutationPermissionStatus GetPermissionStatus(PdfMutationPlan plan, bool hasSignatures) {
        if (!hasSignatures) {
            return PdfSignatureMutationPermissionStatus.NotApplicableUnsigned;
        }

        if (!plan.CanExecute) {
            return PdfSignatureMutationPermissionStatus.Forbidden;
        }

        return plan.ExecutionMode == PdfMutationExecutionMode.AppendOnly
            ? PdfSignatureMutationPermissionStatus.Permitted
            : PdfSignatureMutationPermissionStatus.Indeterminate;
    }

    private static bool HasExtendedRevisionChain(PdfDocumentSecurityInfo before, PdfDocumentSecurityInfo after) =>
        before.LastStartXrefOffset.HasValue &&
        after.RevisionCount > before.RevisionCount &&
        after.Revisions.Any(revision => revision.PreviousXrefOffset == before.LastStartXrefOffset);

    /// <summary>
    /// An update to an input without a readable cross-reference chain first adds an index of the input's objects, which
    /// takes the place of the revision its /Prev would name.
    /// </summary>
    private static bool ContinuesRebuiltIndex(PdfDocumentSecurityInfo before, PdfDocumentSecurityInfo after) =>
        after.StartXrefCount > before.StartXrefCount + 1 &&
        after.Revisions.Any(revision => revision.PreviousXrefOffset == after.StartXrefOffsets[before.StartXrefCount]);

    private static PdfSignatureValidationResult? FindMatchingSignature(
        IReadOnlyList<PdfSignatureValidationResult> signatures,
        PdfSignatureInfo signature) {
        for (int i = 0; i < signatures.Count; i++) {
            PdfSignatureInfo candidate = signatures[i].Signature;
            if (candidate.ObjectNumber == signature.ObjectNumber &&
                string.Equals(candidate.FieldName, signature.FieldName, StringComparison.Ordinal)) {
                return signatures[i];
            }
        }

        return null;
    }

    private static long? GetSignedLength(PdfSignatureInfo signature) {
        if (signature.ByteRangeValues.Count < 4) {
            return null;
        }

        long secondOffset = signature.ByteRangeValues[2];
        long secondLength = signature.ByteRangeValues[3];
        return secondOffset >= 0 && secondLength >= 0 && secondOffset <= long.MaxValue - secondLength
            ? secondOffset + secondLength
            : null;
    }

    private static bool HasEquivalentActiveSignatureDefinition(
        PdfSignatureInfo before,
        PdfSignatureInfo after,
        Dictionary<int, PdfIndirectObject> beforeObjects,
        Dictionary<int, PdfIndirectObject> afterObjects) {
        if (before.ObjectNumber != after.ObjectNumber || before.FieldObjectNumber != after.FieldObjectNumber) return false;
        int comparedNodes = 0;
        var visitedReferences = new HashSet<string>(StringComparer.Ordinal);
        if (!TryCompareObjectGraph(before.ObjectNumber, beforeObjects, afterObjects, visitedReferences, 0, ref comparedNodes, fieldHierarchy: false)) return false;
        return !before.FieldObjectNumber.HasValue ||
            TryCompareObjectGraph(before.FieldObjectNumber.Value, beforeObjects, afterObjects, visitedReferences, 0, ref comparedNodes, fieldHierarchy: true);
    }

    private static bool TryCompareObjectGraph(
        int objectNumber,
        Dictionary<int, PdfIndirectObject> beforeObjects,
        Dictionary<int, PdfIndirectObject> afterObjects,
        ISet<string> visitedReferences,
        int depth,
        ref int comparedNodes,
        bool fieldHierarchy) {
        if (!beforeObjects.TryGetValue(objectNumber, out PdfIndirectObject? before) ||
            !afterObjects.TryGetValue(objectNumber, out PdfIndirectObject? after) ||
            before.Generation != after.Generation) return false;
        return TryCompareObjectGraph(before.Value, after.Value, beforeObjects, afterObjects, visitedReferences, depth, ref comparedNodes, fieldHierarchy);
    }

    private static bool TryCompareObjectGraph(
        PdfObject before,
        PdfObject after,
        Dictionary<int, PdfIndirectObject> beforeObjects,
        Dictionary<int, PdfIndirectObject> afterObjects,
        ISet<string> visitedReferences,
        int depth,
        ref int comparedNodes,
        bool fieldHierarchy = false) {
        if (depth > 64 || ++comparedNodes > 4096 || before.GetType() != after.GetType()) return false;
        if (before is PdfNull) return true;
        if (before is PdfNumber beforeNumber && after is PdfNumber afterNumber) return beforeNumber.Value.Equals(afterNumber.Value);
        if (before is PdfBoolean beforeBoolean && after is PdfBoolean afterBoolean) return beforeBoolean.Value == afterBoolean.Value;
        if (before is PdfName beforeName && after is PdfName afterName) return string.Equals(beforeName.Name, afterName.Name, StringComparison.Ordinal);
        if (before is PdfStringObj beforeString && after is PdfStringObj afterString) {
            return beforeString.UseTextStringEncoding == afterString.UseTextStringEncoding && beforeString.RawBytes.SequenceEqual(afterString.RawBytes);
        }
        if (before is PdfReference beforeReference && after is PdfReference afterReference) {
            if (beforeReference.ObjectNumber != afterReference.ObjectNumber || beforeReference.Generation != afterReference.Generation) return false;
            string key = beforeReference.ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" +
                beforeReference.Generation.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                (fieldHierarchy ? ":field" : ":definition");
            return !visitedReferences.Add(key) || TryCompareObjectGraph(beforeReference.ObjectNumber, beforeObjects, afterObjects, visitedReferences, depth + 1, ref comparedNodes, fieldHierarchy);
        }
        if (before is PdfArray beforeArray && after is PdfArray afterArray) {
            if (beforeArray.Items.Count != afterArray.Items.Count) return false;
            for (int index = 0; index < beforeArray.Items.Count; index++) {
                if (!TryCompareObjectGraph(beforeArray.Items[index], afterArray.Items[index], beforeObjects, afterObjects, visitedReferences, depth + 1, ref comparedNodes, fieldHierarchy)) return false;
            }
            return true;
        }
        if (before is PdfDictionary beforeDictionary && after is PdfDictionary afterDictionary) {
            if (beforeDictionary.Items.Count != afterDictionary.Items.Count) return false;
            foreach (KeyValuePair<string, PdfObject> entry in beforeDictionary.Items) {
                if (!afterDictionary.Items.TryGetValue(entry.Key, out PdfObject? afterValue)) return false;
                if ((fieldHierarchy && entry.Key == "P" || entry.Key == "Data" && beforeDictionary.Items.ContainsKey("TransformMethod")) &&
                    entry.Value is PdfReference target && afterValue is PdfReference afterTarget) {
                    // The widget owns its page identity, not the page's content or attributes. A signature reference names
                    // the catalog the same way, and what may change below it is for the permission result.
                    if (target.ObjectNumber != afterTarget.ObjectNumber || target.Generation != afterTarget.Generation) return false;
                    continue;
                }
                bool childFieldHierarchy = fieldHierarchy && (entry.Key == "Kids" || entry.Key == "Parent");
                if (!TryCompareObjectGraph(entry.Value, afterValue, beforeObjects, afterObjects, visitedReferences, depth + 1, ref comparedNodes, childFieldHierarchy)) return false;
            }
            return true;
        }
        if (before is PdfStream beforeStream && after is PdfStream afterStream) {
            if (beforeStream.Data.Length > 1_048_576 || !beforeStream.Data.SequenceEqual(afterStream.Data)) return false;
            return TryCompareObjectGraph(beforeStream.Dictionary, afterStream.Dictionary, beforeObjects, afterObjects, visitedReferences, depth + 1, ref comparedNodes, fieldHierarchy: false);
        }
        return false;
    }

    private static int[] FindRevisionEnds(byte[] pdf, CancellationToken cancellationToken) {
        byte[] marker = Encoding.ASCII.GetBytes("%%EOF");
        var ends = new List<int>();
        for (int i = 0; i <= pdf.Length - marker.Length; i++) {
            if ((i & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!MatchesAt(pdf, marker, i)) {
                continue;
            }

            int end = i + marker.Length;
            while (end < pdf.Length && (pdf[end] == (byte)'\r' || pdf[end] == (byte)'\n')) {
                if ((end & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                end++;
            }

            ends.Add(end);
            i += marker.Length - 1;
        }

        return ends.ToArray();
    }

    private static int[] GetCoveredRevisions(int[] revisionEnds, long? signedLength) {
        if (!signedLength.HasValue) {
            return Array.Empty<int>();
        }

        var covered = new List<int>();
        for (int i = 0; i < revisionEnds.Length; i++) {
            if (revisionEnds[i] <= signedLength.Value) {
                covered.Add(i + 1);
            }
        }

        return covered.ToArray();
    }

    private static bool HasLaterRevisions(
        PdfSignatureValidationResult signature,
        int[] coveredRevisions,
        PdfDocumentSecurityInfo security) =>
        coveredRevisions.Length > 0
            ? security.RevisionCount > coveredRevisions[coveredRevisions.Length - 1]
            : signature.UnsignedByteCount.GetValueOrDefault() > 0 || security.HasIncrementalUpdates;

    private static bool HasExactPrefix(byte[] value, byte[] prefix, CancellationToken cancellationToken) {
        if (value.Length < prefix.Length) {
            return false;
        }

        for (int i = 0; i < prefix.Length; i++) {
            if ((i & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (value[i] != prefix[i]) {
                return false;
            }
        }

        return true;
    }

    private static bool MatchesAt(byte[] value, byte[] expected, int offset) {
        for (int i = 0; i < expected.Length; i++) {
            if (value[offset + i] != expected[i]) {
                return false;
            }
        }

        return true;
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> BuildDiagnostics(
        PdfMutationPlan plan,
        PdfSignatureValidationReport before,
        bool prefixPreserved,
        bool revisionChainExtended,
        IReadOnlyList<PdfSignatureMutationResult> results) {
        var diagnostics = new List<string>();
        diagnostics.Add(plan.CanExecute ? "Mutation.Permitted" : "Mutation.Forbidden");
        diagnostics.Add(prefixPreserved ? "Bytes.InputPrefixPreserved" : "Bytes.InputPrefixChanged");
        diagnostics.Add(revisionChainExtended ? "Revisions.ChainExtended" : "Revisions.ChainNotExtended");
        if (!before.HasSignatures) {
            diagnostics.Add("Signatures.None");
        } else if (results.All(static result => result.IsStructurallyPreserved)) {
            diagnostics.Add("Signatures.StructurallyPreserved");
        } else {
            diagnostics.Add("Signatures.StructuralPreservationFailed");
        }

        return diagnostics.AsReadOnly();
    }
}
