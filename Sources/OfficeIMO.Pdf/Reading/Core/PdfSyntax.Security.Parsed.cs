namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private static readonly string[] SignatureMarkerNames = { "ByteRange", "SigFlags", "Sig" };
    private static readonly string[] ByteRangeMarkerNames = { "ByteRange" };

    /// <summary>
    /// Builds security and revision evidence for a clear-text artifact emitted by
    /// <see cref="PdfFileAssembler"/>. Callers must only use this after the rewrite
    /// planner has accepted the source and the canonical assembler has produced the bytes.
    /// </summary>
    internal static PdfDocumentSecurityInfo ReadRewrittenOutputSecurityInfo(
        byte[] pdf,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfLoadOptions options,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(trailerRaw, nameof(trailerRaw));
        Guard.NotNull(options, nameof(options));
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadLimits limits = options.Limits;
        var trailerReferences = ReadTrailerReferences(trailerRaw, "Encrypt", "Root", "Info", limits, cancellationToken);
        if (trailerReferences.First is not null) {
            throw new InvalidDataException("The canonical clear-text rewrite unexpectedly emitted an encryption reference.");
        }

        if (!TryGetLatestStartXrefOffset(new PdfByteContentText(pdf), out int startXrefOffset, cancellationToken)) {
            throw new InvalidDataException("The canonical full rewrite did not contain a readable terminal cross-reference pointer.");
        }

        return CreateSingleXrefSecurityInfo(
            trailerReferences.Second, trailerReferences.Third, startXrefOffset, PdfRewriteFileForm.Read(objects), cancellationToken);
    }

    private static PdfDocumentSecurityInfo CreateSingleXrefSecurityInfo(
        PdfReference? rootReference,
        PdfReference? infoReference,
        int startXrefOffset,
        PdfFileForm form,
        CancellationToken cancellationToken) {
        IReadOnlyList<int> startXrefOffsets = new[] { startXrefOffset };
        IReadOnlyList<int> previousXrefOffsets = Array.Empty<int>();
        IReadOnlyList<PdfDocumentRevisionInfo> revisions = BuildRevisionInfo(startXrefOffsets, previousXrefOffsets);
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfDocumentSecurityInfo(
            hasEncryption: false,
            encryptObjectNumber: null,
            encryptionFilter: null,
            encryptionSubFilter: null,
            encryptionVersion: null,
            encryptionRevision: null,
            encryptionLengthBits: null,
            encryptionPermissions: null,
            encryptMetadata: null,
            PdfPasswordAuthenticationRole.None,
            hasSignatures: false,
            Array.Empty<int>(),
            Array.Empty<string>(),
            Array.Empty<PdfSignatureInfo>(),
            signatureValueCount: 0,
            hasByteRange: false,
            byteRangeValueCount: 0,
            acroFormSignatureFlags: null,
            hasDocMdpPermissions: false,
            docMdpSignatureObjectNumber: null,
            docMdpTransformMethod: null,
            docMdpTransformVersion: null,
            docMdpPermissionLevel: null,
            hasUsageRights: false,
            Array.Empty<int>(),
            Array.Empty<string>(),
            PdfDocumentDssInfo.Empty,
            rootReference?.ObjectNumber,
            rootReference?.Generation,
            infoReference?.ObjectNumber,
            infoReference?.Generation,
            hasTrailerId: true,
            startXrefCount: 1,
            lastStartXrefOffset: startXrefOffset,
            startXrefOffsets,
            previousXrefOffsets,
            revisions,
            hasPreviousRevision: false,
            hasXrefStreams: form != PdfFileForm.ClassicTable,
            hasObjectStreams: form == PdfFileForm.ObjectStreams);
    }

    internal static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        ReadOnlyMemory<byte> pdf,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfDocumentSecurityInfo fallback,
        PdfRepairReport repairReport,
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ReadDocumentSecurityInfo(new PdfByteContentText(pdf), objects, trailerRaw, fallback, repairReport, options, cancellationToken);

    internal static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        PdfByteContentText pdf,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfDocumentSecurityInfo fallback,
        PdfRepairReport repairReport,
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        ReadDocumentSecurityInfo(pdf, objects, trailerRaw, fallback, repairReport, options,
            resolveMissingTrailerReferencesFromSource: false, cancellationToken);

    /// <summary>
    /// Completes a <see cref="ReadSourceSecurityFallback"/> result with the parsed object graph. /Root and /Info that
    /// the trailer does not name are read from the source, as the complete source pass would have read them.
    /// </summary>
    internal static PdfDocumentSecurityInfo CompleteSourceSecurityFallback(
        PdfByteContentText pdf,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfDocumentSecurityInfo sourceFallback,
        PdfRepairReport repairReport,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) =>
        ReadDocumentSecurityInfo(pdf, objects, trailerRaw, sourceFallback, repairReport, options,
            resolveMissingTrailerReferencesFromSource: true, cancellationToken);

    private static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        PdfByteContentText pdf,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfDocumentSecurityInfo fallback,
        PdfRepairReport repairReport,
        PdfLoadOptions? options,
        bool resolveMissingTrailerReferencesFromSource,
        CancellationToken cancellationToken) {
        Guard.NotNull(objects, nameof(objects));
        Guard.NotNull(fallback, nameof(fallback));
        cancellationToken.ThrowIfCancellationRequested();

        PdfReadLimits limits = options?.Limits ?? new PdfReadLimits();
        var trailerReferences = ReadTrailerReferences(trailerRaw, "Encrypt", "Root", "Info", limits, cancellationToken);
        PdfReference? encryptReference = trailerReferences.First;
        int? encryptObjectNumber = encryptReference?.ObjectNumber;
        string? encryptionFilter = null;
        string? encryptionSubFilter = null;
        int? encryptionVersion = null;
        int? encryptionRevision = null;
        int? encryptionLengthBits = null;
        int? encryptionPermissions = null;
        bool? encryptMetadata = null;
        PdfPasswordAuthenticationRole passwordAuthenticationRole = fallback.PasswordAuthenticationRole;
        PdfDictionary? parsedEncryptionDictionary = ReadEncryptionDictionary(objects, trailerRaw, encryptReference, limits, cancellationToken);
        bool hasEncryption = encryptObjectNumber.HasValue || parsedEncryptionDictionary is not null;
        if (parsedEncryptionDictionary is not null) {
            encryptionFilter = TryReadName(parsedEncryptionDictionary, "Filter");
            encryptionSubFilter = TryReadName(parsedEncryptionDictionary, "SubFilter");
            encryptionVersion = TryReadEncryptionInteger(objects, parsedEncryptionDictionary, "V", cancellationToken);
            encryptionRevision = TryReadEncryptionInteger(objects, parsedEncryptionDictionary, "R", cancellationToken);
            encryptionLengthBits = TryReadEncryptionInteger(objects, parsedEncryptionDictionary, "Length", cancellationToken);
            encryptionPermissions = TryReadPermissionMask(objects, parsedEncryptionDictionary, cancellationToken);
            encryptMetadata = TryReadEncryptionBoolean(objects, parsedEncryptionDictionary, "EncryptMetadata", cancellationToken);
            if (TryCreateDecryptor(objects, trailerRaw, options, out PdfStandardSecurityHandler? authenticatedHandler, cancellationToken) &&
                authenticatedHandler is not null) {
                passwordAuthenticationRole = authenticatedHandler.AuthenticationRole;
                encryptionPermissions = authenticatedHandler.RecipientPermissions ?? encryptionPermissions;
            }
        }

        var signatureFieldObjectNumbers = new List<int>();
        var signatureFieldNames = new List<string>();
        var seenFieldNames = new HashSet<string>(StringComparer.Ordinal);
        var signatures = new List<PdfSignatureInfo>();
        var signatureFieldsByValue = new Dictionary<int, SignatureFieldState>();
        int signatureValueCount = 0;
        int byteRangeValueCount = 0;
        int? acroFormSignatureFlags = null;
        bool hasDocMdpPermissions = false;
        int? docMdpSignatureObjectNumber = null;
        string? docMdpTransformMethod = null;
        string? docMdpTransformVersion = null;
        int? docMdpPermissionLevel = null;
        bool hasUsageRights = false;
        var usageRightsObjectNumbers = new List<int>();
        var usageRightsFormPermissions = new List<string>();
        PdfDocumentDssInfo documentSecurityStore = PdfDocumentDssInfo.Empty;
        SecurityObjectOrder orderedObjects = OrderSecurityObjects(objects, cancellationToken);
        var fieldNameReader = new SignatureFieldNameReader(objects, limits, cancellationToken);
        bool hasParsedSignatureMarker = false;
        bool hasParsedByteRangeMarker = false;

        PdfDictionary? catalog = FindCatalog(objects, trailerRaw, cancellationToken);
        if (catalog is not null) {
            cancellationToken.ThrowIfCancellationRequested();
            documentSecurityStore = ReadDocumentSecurityStoreInfo(objects, catalog, cancellationToken);
            ReadCatalogSecurityState(
                objects,
                catalog,
                out acroFormSignatureFlags,
                out hasDocMdpPermissions,
                out docMdpSignatureObjectNumber,
                out docMdpTransformMethod,
                out docMdpTransformVersion,
                out docMdpPermissionLevel,
                out hasUsageRights,
                usageRightsObjectNumbers,
                usageRightsFormPermissions,
                cancellationToken);
        }

        foreach (var entry in orderedObjects) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsUnbuiltWithoutSignatureData(entry.Value)) continue;
            if (!hasParsedSignatureMarker || !hasParsedByteRangeMarker) {
                CollectParsedSignatureMarkers(
                    entry.Value.Value,
                    ref hasParsedSignatureMarker,
                    ref hasParsedByteRangeMarker,
                    cancellationToken);
            }
            PdfDictionary? dictionary = entry.Value.Value switch {
                PdfDictionary directDictionary => directDictionary,
                PdfStream stream => stream.Dictionary,
                _ => null
            };

            if (dictionary is null) {
                continue;
            }

            if (fieldNameReader.TryRead(dictionary, out string? fieldName)) {
                signatureFieldObjectNumbers.Add(entry.Key);
                if (!string.IsNullOrEmpty(fieldName) && seenFieldNames.Add(fieldName!)) {
                    signatureFieldNames.Add(fieldName!);
                }

                if (dictionary.Items.TryGetValue("V", out PdfObject? valueObject) &&
                    valueObject is PdfReference valueReference) {
                    signatureFieldsByValue[valueReference.ObjectNumber] = new SignatureFieldState(
                        entry.Key,
                        fieldName,
                        ReadSignatureFieldLockInfo(objects, dictionary, cancellationToken),
                        ReadSignatureSeedValueInfo(objects, dictionary, cancellationToken));
                }
            }
        }

        foreach (var entry in orderedObjects) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsUnbuiltWithoutSignatureData(entry.Value)) continue;
            PdfDictionary? dictionary = entry.Value.Value switch {
                PdfDictionary directDictionary => directDictionary,
                PdfStream stream => stream.Dictionary,
                _ => null
            };

            if (dictionary is null) {
                continue;
            }

            bool isSignatureValue = TryReadName(objects, dictionary, "Type") == "Sig";
            if (TryReadByteRangeValues(objects, dictionary, out IReadOnlyList<long> currentByteRangeValues, cancellationToken)) {
                isSignatureValue = true;
                byteRangeValueCount += currentByteRangeValues.Count;
            }

            if (isSignatureValue) {
                signatureValueCount++;
                signatureFieldsByValue.TryGetValue(entry.Key, out SignatureFieldState? field);
                signatures.Add(ReadSignatureInfo(
                    objects,
                    entry.Key,
                    dictionary,
                    field,
                    currentByteRangeValues,
                    cancellationToken));
            }
        }

        PdfReference? rootReference = trailerReferences.Second;
        PdfReference? infoReference = trailerReferences.Third;
        PdfReference? sourceRootReference = rootReference is null && resolveMissingTrailerReferencesFromSource
            ? TryReadLastReference(pdf, "Root", cancellationToken)
            : null;
        PdfReference? sourceInfoReference = infoReference is null && resolveMissingTrailerReferencesFromSource
            ? TryReadLastReference(pdf, "Info", cancellationToken)
            : null;
        int? rootObjectNumber = rootReference?.ObjectNumber ?? sourceRootReference?.ObjectNumber ?? fallback.RootObjectNumber;
        int? rootObjectGeneration = rootReference?.Generation ?? sourceRootReference?.Generation ?? fallback.RootObjectGeneration;
        int? infoObjectNumber = infoReference?.ObjectNumber ?? sourceInfoReference?.ObjectNumber ?? fallback.InfoObjectNumber;
        int? infoObjectGeneration = infoReference?.Generation ?? sourceInfoReference?.Generation ?? fallback.InfoObjectGeneration;
        bool hasSignatures = hasParsedSignatureMarker;
        if (!hasSignatures && repairReport.HasIncompleteObjectCoverage) {
            hasSignatures = ContainsAnyPdfName(pdf, SignatureMarkerNames, cancellationToken);
        }
        bool hasByteRange = byteRangeValueCount > 0 || hasParsedByteRangeMarker;
        if (!hasByteRange && hasSignatures && repairReport.HasIncompleteObjectCoverage) {
            hasByteRange = ContainsAnyPdfName(pdf, ByteRangeMarkerNames, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return new PdfDocumentSecurityInfo(
            hasEncryption,
            encryptObjectNumber,
            encryptionFilter,
            encryptionSubFilter,
            encryptionVersion,
            encryptionRevision,
            encryptionLengthBits,
            encryptionPermissions,
            encryptMetadata,
            passwordAuthenticationRole,
            hasSignatures || signatureFieldObjectNumbers.Count > 0 || signatureValueCount > 0,
            signatureFieldObjectNumbers.Count == 0 ? Array.Empty<int>() : signatureFieldObjectNumbers.AsReadOnly(),
            signatureFieldNames.Count == 0 ? Array.Empty<string>() : signatureFieldNames.AsReadOnly(),
            signatures.Count == 0 ? Array.Empty<PdfSignatureInfo>() : signatures.AsReadOnly(),
            signatureValueCount,
            hasByteRange,
            byteRangeValueCount,
            acroFormSignatureFlags,
            hasDocMdpPermissions,
            docMdpSignatureObjectNumber,
            docMdpTransformMethod,
            docMdpTransformVersion,
            docMdpPermissionLevel,
            hasUsageRights,
            usageRightsObjectNumbers.Count == 0 ? Array.Empty<int>() : usageRightsObjectNumbers.AsReadOnly(),
            usageRightsFormPermissions.Count == 0 ? Array.Empty<string>() : usageRightsFormPermissions.AsReadOnly(),
            documentSecurityStore,
            rootObjectNumber,
            rootObjectGeneration,
            infoObjectNumber,
            infoObjectGeneration,
            fallback.HasTrailerId,
            fallback.StartXrefCount,
            fallback.LastStartXrefOffset,
            fallback.StartXrefOffsets,
            fallback.PreviousXrefOffsets,
            fallback.Revisions,
            fallback.HasPreviousRevision,
            fallback.HasXrefStreams,
            fallback.HasObjectStreams);
    }

    // An object that has not been built and holds no signature names or indirect /FT or /Type
    // cannot be a signature field or value, so the signature passes leave it unparsed.
    private static bool IsUnbuiltWithoutSignatureData(PdfIndirectObject indirect) =>
        indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) && !summary.MayCarrySignatureData;

    private static void CollectParsedSignatureMarkers(
        PdfObject value,
        ref bool hasSignatureMarker,
        ref bool hasByteRangeMarker,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfName name:
                CollectParsedSignatureMarker(name.Name, ref hasSignatureMarker, ref hasByteRangeMarker);
                return;
            case PdfDictionary dictionary:
                foreach (KeyValuePair<string, PdfObject> item in dictionary.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    CollectParsedSignatureMarker(item.Key, ref hasSignatureMarker, ref hasByteRangeMarker);
                    if (hasSignatureMarker && hasByteRangeMarker) return;
                    CollectParsedSignatureMarkers(item.Value, ref hasSignatureMarker, ref hasByteRangeMarker, cancellationToken);
                    if (hasSignatureMarker && hasByteRangeMarker) return;
                }
                return;
            case PdfArray array:
                foreach (PdfObject item in array.Items) {
                    CollectParsedSignatureMarkers(item, ref hasSignatureMarker, ref hasByteRangeMarker, cancellationToken);
                    if (hasSignatureMarker && hasByteRangeMarker) return;
                }
                return;
            case PdfStream stream:
                CollectParsedSignatureMarkers(stream.Dictionary, ref hasSignatureMarker, ref hasByteRangeMarker, cancellationToken);
                return;
        }
    }

    private static void CollectParsedSignatureMarker(
        string name,
        ref bool hasSignatureMarker,
        ref bool hasByteRangeMarker) {
        if (name == "ByteRange") {
            hasByteRangeMarker = true;
            hasSignatureMarker = true;
        } else if (name == "SigFlags" || name == "Sig") {
            hasSignatureMarker = true;
        }
    }
}
