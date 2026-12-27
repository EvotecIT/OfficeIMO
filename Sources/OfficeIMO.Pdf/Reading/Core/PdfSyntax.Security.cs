namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {

    internal static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        byte[] pdf,
        PdfLoadOptions? options = null,
        bool includeParsedDetails = true,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        return ReadDocumentSecurityInfo((ReadOnlyMemory<byte>)pdf, options, includeParsedDetails, cancellationToken);
    }

    internal static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        ReadOnlyMemory<byte> pdf,
        PdfLoadOptions? options,
        bool includeParsedDetails,
        CancellationToken cancellationToken) =>
        ReadDocumentSecurityInfo(new PdfByteContentText(pdf), options, includeParsedDetails, cancellationToken);

    internal static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        PdfByteContentText pdf,
        PdfLoadOptions? options,
        bool includeParsedDetails,
        CancellationToken cancellationToken) =>
        ReadDocumentSecurityInfo(pdf, options, includeParsedDetails, sourceFallbackOnly: false, cancellationToken);

    /// <summary>
    /// Reads only the source evidence that the parsed security pass takes from its fallback: raw markers, startxref
    /// offsets and revisions. The parsed pass reads encryption from the object graph and resolves /Root and /Info from
    /// the source only when the trailer has no such reference, so those source scans are left to it.
    /// </summary>
    internal static PdfDocumentSecurityInfo ReadSourceSecurityFallback(
        PdfByteContentText pdf,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) =>
        ReadDocumentSecurityInfo(pdf, options, includeParsedDetails: false, sourceFallbackOnly: true, cancellationToken);

    private static PdfDocumentSecurityInfo ReadDocumentSecurityInfo(
        PdfByteContentText pdf,
        PdfLoadOptions? options,
        bool includeParsedDetails,
        bool sourceFallbackOnly,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadLimits limits = options?.Limits ?? new PdfReadLimits();
        limits.Validate();
        if (pdf.Length > limits.MaxInputBytes) {
            throw PdfReadLimit.InputTooLarge(limits.MaxInputBytes, pdf.Length);
        }

        // The raw marker phase scans bytes directly. Latin-1 maps every byte to the code unit with the same value,
        // so these scans match the decoded text without materializing a second copy of the file.
        PdfByteContentText input = pdf;
        // The detailed path below already parses the object graph and derives signature
        // fields and values from it. Keep this initial fallback marker scan raw so a
        // cancellation-aware caller does not pay for a second, tokenless parse.
        input.BeginRawSecurityScan();
        RawSecurityMarkers markers = ScanRawSecurityMarkers(input, cancellationToken);
        int? encryptObjectNumber = sourceFallbackOnly ? null : TryReadLastReferenceObjectNumber(input, "Encrypt", cancellationToken);
        bool hasEncryption = encryptObjectNumber.HasValue;
        bool hasSignatures = markers.HasSignatures;
        bool hasByteRange = markers.HasByteRange;
        IReadOnlyList<int> startXrefOffsets = ReadStartXrefOffsets(input, limits.MaxRevisions, cancellationToken);
        int startXrefCount = startXrefOffsets.Count;
        int? lastStartXrefOffset = startXrefOffsets.Count == 0 ? null : startXrefOffsets[startXrefOffsets.Count - 1];
        IReadOnlyList<int> previousXrefOffsets = markers.FirstPrevious < 0
            ? Array.Empty<int>()
            : ReadIntegerNameValues(input, "Prev", markers.FirstPrevious, limits.MaxRevisions, cancellationToken);
        bool hasPreviousRevision = previousXrefOffsets.Count > 0;
        IReadOnlyList<PdfDocumentRevisionInfo> revisions = BuildRevisionInfo(startXrefOffsets, previousXrefOffsets);
        bool hasXrefStreams = markers.HasXrefStreams;
        bool hasObjectStreams = markers.HasObjectStreams;
        bool hasTrailerId = markers.HasTrailerId;

        PdfReference? rootReference = sourceFallbackOnly ? null : TryReadLastReference(input, "Root", cancellationToken);
        int? rootObjectNumber = rootReference?.ObjectNumber;
        int? rootObjectGeneration = rootReference?.Generation;
        PdfReference? infoReference = sourceFallbackOnly ? null : TryReadLastReference(input, "Info", cancellationToken);
        int? infoObjectNumber = infoReference?.ObjectNumber;
        int? infoObjectGeneration = infoReference?.Generation;
        string? encryptionFilter = null;
        string? encryptionSubFilter = null;
        int? encryptionVersion = null;
        int? encryptionRevision = null;
        int? encryptionLengthBits = null;
        int? encryptionPermissions = null;
        bool? encryptMetadata = null;
        PdfPasswordAuthenticationRole passwordAuthenticationRole = PdfPasswordAuthenticationRole.None;

        if (encryptObjectNumber.HasValue &&
            TryReadObjectDictionary(pdf, encryptObjectNumber.Value, out PdfDictionary? encryptionDictionary, cancellationToken) &&
            encryptionDictionary is not null) {
            encryptionFilter = TryReadName(encryptionDictionary, "Filter");
            encryptionSubFilter = TryReadName(encryptionDictionary, "SubFilter");
            encryptionVersion = TryReadInteger(encryptionDictionary, "V");
            encryptionRevision = TryReadInteger(encryptionDictionary, "R");
            encryptionLengthBits = TryReadInteger(encryptionDictionary, "Length");
            encryptionPermissions = TryReadPermissionMask(encryptionDictionary);
            encryptMetadata = TryReadBoolean(encryptionDictionary, "EncryptMetadata");
        }

        var signatureFieldObjectNumbers = new List<int>();
        var signatureFieldNames = new List<string>();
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

        if (includeParsedDetails) {
            try {
                var (objects, trailerRaw) = ParseObjectsCore(
                    pdf,
                    options,
                    out PdfRepairReport repairReport,
                    out _,
                    retainOwnedStreamSlices: false, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                rootReference = ReadTrailerReference(trailerRaw, "Root", limits, cancellationToken);
                if (rootReference is not null) {
                    rootObjectNumber = rootReference.ObjectNumber;
                    rootObjectGeneration = rootReference.Generation;
                }

                infoReference = ReadTrailerReference(trailerRaw, "Info", limits, cancellationToken);
                if (infoReference is not null) {
                    infoObjectNumber = infoReference.ObjectNumber;
                    infoObjectGeneration = infoReference.Generation;
                }

                PdfReference? encryptReference = ReadTrailerReference(trailerRaw, "Encrypt", limits, cancellationToken);
                encryptObjectNumber = encryptReference?.ObjectNumber;
                encryptionFilter = null;
                encryptionSubFilter = null;
                encryptionVersion = null;
                encryptionRevision = null;
                encryptionLengthBits = null;
                encryptionPermissions = null;
                encryptMetadata = null;
                PdfDictionary? parsedEncryptionDictionary = ReadEncryptionDictionary(objects, trailerRaw, encryptReference, limits, cancellationToken);
                hasEncryption = encryptReference is not null || parsedEncryptionDictionary is not null;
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

                PdfDictionary? catalog = FindCatalog(objects, trailerRaw, cancellationToken);
                if (catalog is not null) {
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

                var orderedObjects = OrderSecurityObjects(objects, cancellationToken);
                var fieldNameReader = new SignatureFieldNameReader(objects, limits, cancellationToken);
                var seenFieldNames = new HashSet<string>(StringComparer.Ordinal);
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
                        signatureFieldsByValue.TryGetValue(entry.Key, out var field);
                        signatures.Add(ReadSignatureInfo(
                            objects,
                            entry.Key,
                            dictionary,
                            field,
                            currentByteRangeValues,
                            cancellationToken));
                    }
                }
                // Successful parsing supersedes raw fallback markers: opaque strings and
                // stream payloads are not signature dictionaries or byte-range arrays.
                hasSignatures = ContainsAnyDocumentPdfName(pdf, objects, repairReport, cancellationToken, "ByteRange", "SigFlags", "Sig");
                hasByteRange = hasSignatures && ContainsAnyDocumentPdfName(pdf, objects, repairReport, cancellationToken, "ByteRange");
            } catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not StackOverflowException) {
                signatureValueCount = markers.ByteRangeCount;
                byteRangeValueCount = 0;
            }
        } else {
            cancellationToken.ThrowIfCancellationRequested();
            signatureValueCount = markers.ByteRangeCount;
            byteRangeValueCount = 0;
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
            byteRangeValueCount > 0 || hasByteRange,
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
            hasTrailerId,
            startXrefCount,
            lastStartXrefOffset,
            startXrefOffsets,
            previousXrefOffsets,
            revisions,
            hasPreviousRevision,
            hasXrefStreams,
            hasObjectStreams);
    }

    private static void ReadCatalogSecurityState(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary catalog,
        out int? acroFormSignatureFlags,
        out bool hasDocMdpPermissions,
        out int? docMdpSignatureObjectNumber,
        out string? docMdpTransformMethod,
        out string? docMdpTransformVersion,
        out int? docMdpPermissionLevel,
        out bool hasUsageRights,
        List<int> usageRightsObjectNumbers,
        List<string> usageRightsFormPermissions,
        CancellationToken cancellationToken) {
        acroFormSignatureFlags = null;
        hasDocMdpPermissions = false;
        docMdpSignatureObjectNumber = null;
        docMdpTransformMethod = null;
        docMdpTransformVersion = null;
        docMdpPermissionLevel = null;
        hasUsageRights = false;

        if (catalog.Items.TryGetValue("AcroForm", out PdfObject? acroFormObject) &&
            ResolveObject(objects, acroFormObject) is PdfDictionary acroForm) {
            acroFormSignatureFlags = TryReadInteger(objects, acroForm, "SigFlags");
        }

        if (catalog.Items.TryGetValue("Perms", out PdfObject? permissionsObject) &&
            ResolveObject(objects, permissionsObject) is PdfDictionary permissions) {
            hasDocMdpPermissions = permissions.Items.ContainsKey("DocMDP");
            if (permissions.Items.TryGetValue("DocMDP", out PdfObject? docMDPObject)) {
                docMdpSignatureObjectNumber = docMDPObject is PdfReference docMDPReference ? docMDPReference.ObjectNumber : null;
                if (ResolveObject(objects, docMDPObject) is PdfDictionary docMDPSignature) {
                    ReadDocMDPTransformState(
                        objects,
                        docMDPSignature,
                        out docMdpTransformMethod,
                        out docMdpTransformVersion,
                        out docMdpPermissionLevel,
                        cancellationToken);
                }
            }

            ReadUsageRightsReference(permissions, "UR", usageRightsObjectNumbers);
            ReadUsageRightsReference(permissions, "UR3", usageRightsObjectNumbers);
            hasUsageRights = permissions.Items.ContainsKey("UR") || permissions.Items.ContainsKey("UR3");
            // UR3 supersedes the legacy UR grant, even when it grants no form rights.
            string effectiveUsageRightsKey = permissions.Items.ContainsKey("UR3") ? "UR3" : "UR";
            ReadUsageRightsFormPermissions(objects, permissions, effectiveUsageRightsKey, usageRightsFormPermissions, cancellationToken);
        }
    }

    private static PdfSignatureInfo ReadSignatureInfo(
        Dictionary<int, PdfIndirectObject> objects,
        int objectNumber,
        PdfDictionary dictionary,
        SignatureFieldState? field,
        IReadOnlyList<long> byteRangeValues,
        CancellationToken cancellationToken) {
        bool hasByteRange = byteRangeValues.Count > 0;
        bool hasContents = dictionary.Items.ContainsKey("Contents");
        int? contentsSizeBytes = TryReadContentsSizeBytes(objects, dictionary);
        int? contentsEncodedSizeBytes = TryReadContentsEncodedSizeBytes(dictionary);
        int referenceCount = TryReadReferenceCount(objects, dictionary);
        PdfSignatureFieldLockInfo? fieldLock = ReadSignatureFieldMdpInfo(objects, dictionary, cancellationToken) ?? field?.FieldLock;

        return new PdfSignatureInfo(
            objectNumber,
            field?.FieldObjectNumber,
            field?.FieldName,
            fieldLock,
            field?.SeedValue,
            TryReadName(objects, dictionary, "Filter"),
            TryReadName(objects, dictionary, "SubFilter"),
            TryReadText(objects, dictionary, "Name"),
            TryReadText(objects, dictionary, "Location"),
            TryReadText(objects, dictionary, "Reason"),
            TryReadText(objects, dictionary, "ContactInfo"),
            TryReadText(objects, dictionary, "M"),
            hasByteRange,
            byteRangeValues,
            byteRangeValues.Count,
            hasContents,
            TryReadContentsBytes(objects, dictionary, cancellationToken),
            contentsSizeBytes,
            contentsEncodedSizeBytes,
            referenceCount);
    }

    private static PdfSignatureSeedValueInfo? ReadSignatureSeedValueInfo(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary signatureField,
        CancellationToken cancellationToken) {
        if (!signatureField.Items.TryGetValue("SV", out PdfObject? seedValueObject) ||
            ResolveObject(objects, seedValueObject) is not PdfDictionary seedValue) {
            return null;
        }

        string? filter = TryReadName(objects, seedValue, "Filter");
        IReadOnlyList<string> subFilters = ReadNameOrTextArray(objects, seedValue, "SubFilter", cancellationToken);
        IReadOnlyList<string> digestMethods = ReadNameOrTextArray(objects, seedValue, "DigestMethod", cancellationToken);
        IReadOnlyList<string> reasons = ReadNameOrTextArray(objects, seedValue, "Reasons", cancellationToken);
        int? flags = TryReadInteger(objects, seedValue, "Ff");
        bool? addRevInfo = TryReadBoolean(objects, seedValue, "AddRevInfo");
        int? mdpPermissionLevel = null;
        if (seedValue.Items.TryGetValue("MDP", out PdfObject? mdpObject) &&
            ResolveObject(objects, mdpObject) is PdfDictionary mdp) {
            mdpPermissionLevel = TryReadInteger(objects, mdp, "P");
        }

        return !string.IsNullOrEmpty(filter) ||
            subFilters.Count > 0 ||
            digestMethods.Count > 0 ||
            reasons.Count > 0 ||
            flags.HasValue ||
            addRevInfo.HasValue ||
            mdpPermissionLevel.HasValue
            ? new PdfSignatureSeedValueInfo(filter, subFilters, digestMethods, reasons, flags, addRevInfo, mdpPermissionLevel)
            : null;
    }

    private static void ReadDocMDPTransformState(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary signature,
        out string? transformMethod,
        out string? transformVersion,
        out int? permissionLevel,
        CancellationToken cancellationToken) {
        transformMethod = null;
        transformVersion = null;
        permissionLevel = null;

        if (!signature.Items.TryGetValue("Reference", out PdfObject? referenceObject) ||
            ResolveObject(objects, referenceObject) is not PdfArray references) {
            return;
        }

        for (int i = 0; i < references.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(objects, references.Items[i]) is not PdfDictionary reference) {
                continue;
            }

            string? currentMethod = TryReadName(objects, reference, "TransformMethod");
            if (!string.Equals(currentMethod, "DocMDP", StringComparison.Ordinal)) {
                continue;
            }

            transformMethod = currentMethod;
            if (reference.Items.TryGetValue("TransformParams", out PdfObject? transformParamsObject) &&
                ResolveObject(objects, transformParamsObject) is PdfDictionary transformParams) {
                transformVersion = TryReadNameOrText(objects, transformParams, "V");
                permissionLevel = TryReadInteger(objects, transformParams, "P");
            }

            return;
        }
    }

    private static void ReadUsageRightsFormPermissions(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary permissions,
        string key,
        List<string> formPermissions,
        CancellationToken cancellationToken) {
        if (!permissions.Items.TryGetValue(key, out PdfObject? signatureObject) ||
            ResolveObject(objects, signatureObject) is not PdfDictionary signature ||
            !signature.Items.TryGetValue("Reference", out PdfObject? referenceObject) ||
            ResolveObject(objects, referenceObject) is not PdfArray references) {
            return;
        }

        const int maxTraversalItems = 8_192;
        // Permissions are only grants. If an input exceeds the semantic work
        // budget, retain no partial grant from earlier arrays.
        if (references.Items.Count > maxTraversalItems) return;
        int remainingItems = maxTraversalItems - references.Items.Count;
        var visitedArrays = new HashSet<PdfArray>();
        var uniquePermissions = new HashSet<string>(formPermissions, StringComparer.Ordinal);
        for (int i = 0; i < references.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(objects, references.Items[i]) is not PdfDictionary reference) {
                continue;
            }

            string? method = TryReadName(objects, reference, "TransformMethod");
            if ((!string.Equals(method, "UR", StringComparison.Ordinal) && !string.Equals(method, "UR3", StringComparison.Ordinal)) ||
                !reference.Items.TryGetValue("TransformParams", out PdfObject? transformParamsObject) ||
                ResolveObject(objects, transformParamsObject) is not PdfDictionary transformParams) {
                continue;
            }

            // ISO 32000-1 Table 255 defaults an absent V to /2.2; an unknown or
            // incorrectly typed version enables no usage rights.
            if (transformParams.Items.ContainsKey("V") &&
                !string.Equals(TryReadName(objects, transformParams, "V"), "2.2", StringComparison.Ordinal)) {
                continue;
            }

            if (!transformParams.Items.TryGetValue("Form", out PdfObject? formObject) ||
                ResolveObject(objects, formObject) is not PdfArray formArray) {
                continue;
            }
            if (!visitedArrays.Add(formArray)) continue;
            if (formArray.Items.Count > remainingItems) {
                formPermissions.Clear();
                return;
            }
            remainingItems -= formArray.Items.Count;

            // Form is an array of names, not the name-or-text shape used by signature seed values.
            // A malformed array cannot establish a grant that permits changing signed input.
            var granted = new List<string>();
            for (int j = 0; j < formArray.Items.Count; j++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (ResolveObject(objects, formArray.Items[j]) is not PdfName name || string.IsNullOrEmpty(name.Name)) {
                    granted.Clear();
                    break;
                }
                granted.Add(name.Name);
            }
            for (int j = 0; j < granted.Count; j++) {
                if (uniquePermissions.Add(granted[j])) {
                    formPermissions.Add(granted[j]);
                }
            }
        }
    }

    private static void ReadUsageRightsReference(PdfDictionary permissions, string key, List<int> objectNumbers) {
        if (permissions.Items.TryGetValue(key, out PdfObject? value) &&
            value is PdfReference reference &&
            !objectNumbers.Contains(reference.ObjectNumber)) {
            objectNumbers.Add(reference.ObjectNumber);
        }
    }

    private static readonly byte[] DictionaryStartMarker = AsciiMarker("<<");
    private static readonly byte[] EndObjectMarker = AsciiMarker("endobj");

    private static bool TryReadObjectDictionary(PdfByteContentText pdf, int objectNumber, out PdfDictionary? dictionary, CancellationToken cancellationToken = default) {
        dictionary = null;
        byte[] objectNumberMarker = AsciiMarker(objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture));
        int searchIndex = 0;
        while (searchIndex < pdf.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int candidateIndex = IndexOfSecurityMarker(pdf, objectNumberMarker, searchIndex, cancellationToken);
            if (candidateIndex < 0) {
                return false;
            }

            int lineStart = candidateIndex;
            while (lineStart > 0 && pdf[lineStart - 1] != '\n' && pdf[lineStart - 1] != '\r') {
                if ((lineStart & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                lineStart--;
            }

            int lineEnd = candidateIndex;
            while (lineEnd < pdf.Length && pdf[lineEnd] != '\n' && pdf[lineEnd] != '\r') {
                if ((lineEnd & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                lineEnd++;
            }

            if (IsSecurityObjectHeader(pdf, lineStart, lineEnd, objectNumber, cancellationToken)) {
                int dictStart = IndexOfSecurityMarker(pdf, DictionaryStartMarker, lineEnd, cancellationToken);
                int objectEnd = IndexOfSecurityMarker(pdf, EndObjectMarker, lineEnd, cancellationToken);
                if (dictStart >= 0 && objectEnd > dictStart) {
                    int dictEnd = FindSecurityDictionaryEnd(pdf, dictStart, objectEnd, cancellationToken);
                    if (dictEnd > dictStart) {
                        int dictTextStart = dictStart + 2;
                        int dictTextLength = SafeSliceLength(pdf.Length, ref dictTextStart, dictEnd - (dictStart + 2), 1_000_000);
                        try {
                            dictionary = ParseDictionary(pdf, dictTextStart, dictTextLength, null, true, cancellationToken);
                            return true;
                        } catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not StackOverflowException) {
                            return false;
                        }
                    }
                }
            }

            // A line has only one possible object header. Do not rescan a long
            // malformed line for each later occurrence of the object number.
            searchIndex = lineEnd < pdf.Length ? lineEnd + 1 : pdf.Length;
        }

        return false;
    }

    private static bool IsSecurityObjectHeader(PdfByteContentText pdf, int lineStart, int lineEnd, int objectNumber,
        CancellationToken cancellationToken) {
        int cursor = lineStart;
        while (cursor < lineEnd && char.IsWhiteSpace((char)pdf[cursor])) {
            if ((cursor & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            cursor++;
        }

        if (!TryReadNonNegativeInteger(pdf, ref cursor, out int foundObjectNumber, cancellationToken) ||
            cursor > lineEnd || foundObjectNumber != objectNumber ||
            !TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) || cursor > lineEnd ||
            !TryReadNonNegativeInteger(pdf, ref cursor, out _, cancellationToken) || cursor > lineEnd ||
            !TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) || cursor > lineEnd ||
            cursor + 3 > lineEnd || pdf[cursor] != 'o' || pdf[cursor + 1] != 'b' || pdf[cursor + 2] != 'j') {
            return false;
        }

        int afterObjectKeyword = cursor + 3;
        return afterObjectKeyword == lineEnd ||
            (!char.IsLetterOrDigit((char)pdf[afterObjectKeyword]) && pdf[afterObjectKeyword] != '_');
    }

    private static IReadOnlyList<int> ReadStartXrefOffsets(PdfByteContentText pdf, int maxRevisions, CancellationToken cancellationToken = default) {
        var offsets = new List<int>();
        int cursor = 0;
        while (TryReadNextStartXrefOffset(pdf, ref cursor, out int offset, cancellationToken)) {
            offsets.Add(offset);
            if (offsets.Count > maxRevisions) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxRevisions), maxRevisions, offsets.Count);
            }
        }

        return offsets.Count == 0 ? Array.Empty<int>() : offsets.AsReadOnly();
    }

    /// <summary>Reads the same bounded decimal revision markers used by raw security inspection.</summary>
    private static readonly byte[] StartXrefMarker = AsciiMarker("startxref");

    private static bool TryReadNextStartXrefOffset(PdfByteContentText pdf, ref int cursor, out int offset, CancellationToken cancellationToken = default) {
        byte[] marker = StartXrefMarker;
        while (cursor < pdf.Length) {
            int markerIndex = IndexOfSecurityMarker(pdf, marker, cursor, cancellationToken);
            if (markerIndex < 0) break;

            cursor = markerIndex + 1;
            int digitIndex = markerIndex + marker.Length;
            if (digitIndex >= pdf.Length || !char.IsWhiteSpace((char)pdf[digitIndex])) continue;
            do {
                if ((digitIndex & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                digitIndex++;
            } while (digitIndex < pdf.Length && char.IsWhiteSpace((char)pdf[digitIndex]));

            int value = 0;
            bool overflow = false;
            int end = digitIndex;
            while (end < pdf.Length && pdf[end] >= '0' && pdf[end] <= '9') {
                if ((end & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                int digit = pdf[end] - '0';
                if (!overflow) {
                    if (value > (int.MaxValue - digit) / 10) overflow = true;
                    else value = value * 10 + digit;
                }
                end++;
            }

            if (end == digitIndex) continue;
            cursor = end;
            if (overflow) continue;
            offset = value;
            return true;
        }

        cursor = pdf.Length;
        offset = 0;
        return false;
    }

    private static IReadOnlyList<int> ReadIntegerNameValues(PdfByteContentText pdf, string key, int searchIndex, int maxValues, CancellationToken cancellationToken = default) {
        var values = new List<int>();
        byte[] token = AsciiMarker("/" + key);
        while (TryFindIntegerNameValue(pdf, token, searchIndex, out int value, out int nextIndex, cancellationToken)) {
            searchIndex = nextIndex;
            // A trailer's value is a direct integer. The same key as an indirect reference, such as an outline item's
            // /Prev 8 0 R, belongs to another dictionary and is not a revision link.
            if (IsReferenceTail(pdf, nextIndex, cancellationToken)) continue;
            values.Add(value);
            if (values.Count > maxValues) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxRevisions), maxValues, values.Count);
            }
        }

        return values.Count == 0 ? Array.Empty<int>() : values.AsReadOnly();
    }

    private static IReadOnlyList<PdfDocumentRevisionInfo> BuildRevisionInfo(IReadOnlyList<int> startXrefOffsets, IReadOnlyList<int> previousXrefOffsets) {
        if (startXrefOffsets.Count == 0) {
            return Array.Empty<PdfDocumentRevisionInfo>();
        }

        var revisions = new List<PdfDocumentRevisionInfo>(startXrefOffsets.Count);
        int firstPreviousRevisionIndex = Math.Max(0, startXrefOffsets.Count - previousXrefOffsets.Count);
        for (int i = 0; i < startXrefOffsets.Count; i++) {
            int? previousOffset = null;
            int index = i - firstPreviousRevisionIndex;
            if (index >= 0 && index < previousXrefOffsets.Count) {
                previousOffset = previousXrefOffsets[index];
            }

            revisions.Add(new PdfDocumentRevisionInfo(i + 1, startXrefOffsets[i], previousOffset));
        }

        return revisions.AsReadOnly();
    }

    private static int? TryReadLastReferenceObjectNumber(PdfByteContentText pdf, string key, CancellationToken cancellationToken = default) {
        return TryReadLastReference(pdf, key, cancellationToken)?.ObjectNumber;
    }

    private static int? TryReadFirstReferenceObjectNumber(string text, string key) {
        return TryReadFirstReference(text, key)?.ObjectNumber;
    }

    internal static PdfReference? TryReadFirstReference(string text, string key) {
        return TryFindReference(text, "/" + key, 0, out PdfReference? reference, out _)
            ? reference
            : null;
    }

    private static PdfReference? TryReadLastReference(PdfByteContentText pdf, string key, CancellationToken cancellationToken = default) {
        PdfReference? reference = null;
        byte[] token = AsciiMarker("/" + key);
        int searchIndex = 0;
        while (TryFindReference(pdf, token, searchIndex, out PdfReference? candidate, out int nextIndex, cancellationToken)) {
            reference = candidate;
            searchIndex = nextIndex;
        }

        return reference;
    }

    /// <summary>Whether a generation number and R follow an integer, making it an indirect reference.</summary>
    private static bool IsReferenceTail(PdfByteContentText pdf, int cursor, CancellationToken cancellationToken) =>
        TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
        TryReadNonNegativeInteger(pdf, ref cursor, out _, cancellationToken) &&
        TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
        cursor < pdf.Length && pdf[cursor] == 'R' &&
        (cursor + 1 == pdf.Length || !char.IsLetterOrDigit((char)pdf[cursor + 1]));

    private static bool TryFindIntegerNameValue(
        PdfByteContentText pdf,
        byte[] token,
        int searchIndex,
        out int value,
        out int nextIndex,
        CancellationToken cancellationToken = default) {
        value = 0;
        nextIndex = pdf.Length;
        while (searchIndex < pdf.Length) {
            int tokenIndex = IndexOfSecurityMarker(pdf, token, searchIndex, cancellationToken);
            if (tokenIndex < 0) return false;

            int cursor = tokenIndex + token.Length;
            if (TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
                TryReadNonNegativeInteger(pdf, ref cursor, out value, cancellationToken)) {
                nextIndex = cursor;
                return true;
            }

            searchIndex = tokenIndex + token.Length;
        }

        return false;
    }

    private static bool TryFindReference(
        PdfByteContentText pdf,
        byte[] token,
        int searchIndex,
        out PdfReference? reference,
        out int nextIndex,
        CancellationToken cancellationToken = default) {
        reference = null;
        nextIndex = pdf.Length;
        while (searchIndex < pdf.Length) {
            int tokenIndex = IndexOfSecurityMarker(pdf, token, searchIndex, cancellationToken);
            if (tokenIndex < 0) return false;

            int cursor = tokenIndex + token.Length;
            if (TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
                TryReadNonNegativeInteger(pdf, ref cursor, out int objectNumber, cancellationToken) &&
                TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
                TryReadNonNegativeInteger(pdf, ref cursor, out int generation, cancellationToken) &&
                TrySkipRequiredWhitespace(pdf, ref cursor, cancellationToken) &&
                cursor < pdf.Length &&
                pdf[cursor] == 'R') {
                reference = new PdfReference(objectNumber, generation);
                nextIndex = cursor + 1;
                return true;
            }

            searchIndex = tokenIndex + token.Length;
        }

        return false;
    }

    private static bool TryFindReference(
        string text,
        string token,
        int searchIndex,
        out PdfReference? reference,
        out int nextIndex,
        CancellationToken cancellationToken = default) {
        reference = null;
        nextIndex = text.Length;
        while (searchIndex < text.Length) {
            int tokenIndex = IndexOfSecurityMarker(text, token, searchIndex, cancellationToken);
            if (tokenIndex < 0) return false;

            int cursor = tokenIndex + token.Length;
            if (TrySkipRequiredWhitespace(text, ref cursor, cancellationToken) &&
                TryReadNonNegativeInteger(text, ref cursor, out int objectNumber, cancellationToken) &&
                TrySkipRequiredWhitespace(text, ref cursor, cancellationToken) &&
                TryReadNonNegativeInteger(text, ref cursor, out int generation, cancellationToken) &&
                TrySkipRequiredWhitespace(text, ref cursor, cancellationToken) &&
                cursor < text.Length &&
                text[cursor] == 'R') {
                reference = new PdfReference(objectNumber, generation);
                nextIndex = cursor + 1;
                return true;
            }

            searchIndex = tokenIndex + token.Length;
        }

        return false;
    }

    private static int IndexOfSecurityMarker(string text, string marker, int startIndex, CancellationToken cancellationToken) {
        if (!cancellationToken.CanBeCanceled) return text.IndexOf(marker, startIndex, StringComparison.Ordinal);
        const int window = 65536;
        for (int index = startIndex; index < text.Length; index += window) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(text.Length - index, window + marker.Length - 1);
            int found = text.IndexOf(marker, index, count, StringComparison.Ordinal);
            if (found >= 0) return found;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return -1;
    }

    /// <summary>Finds an ASCII marker in raw PDF bytes in windows that observe cancellation.</summary>
    private static int IndexOfSecurityMarker(PdfByteContentText pdf, byte[] marker, int startIndex, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (pdf.TryFindRawSecurityMarker(marker, startIndex, out int cached)) return cached;
        const int window = 65536;
        for (int index = startIndex; index < pdf.Length; index += window) {
            cancellationToken.ThrowIfCancellationRequested();
            int end = (int)Math.Min(pdf.Length, (long)index + window + marker.Length - 1);
            int found = pdf.IndexOfBytes(marker, index, end - index);
            if (found >= 0) return found;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return -1;
    }

    // Returns the first match that lies completely inside [start, end).
    internal static int IndexOfAscii(ReadOnlySpan<byte> pdf, byte[] marker, int start, int end) {
        if (end - start < marker.Length) return -1;
#if NET8_0_OR_GREATER
        int relative = pdf.Slice(start, end - start).IndexOf(marker);
        return relative < 0 ? -1 : start + relative;
#else
        int lastStart = end - marker.Length;
        // Markers such as "/Encrypt" start with a delimiter that occurs every few bytes, so the scan
        // looks for their first letter instead, which leaves far fewer candidates to compare.
        int anchor = 0;
        if (marker.Length > 1 && !IsAsciiLetter(marker[0]) && IsAsciiLetter(marker[1])) anchor = 1;
        int index = start;
        while (index <= lastStart) {
            int found = PdfByteSearch.IndexOf(pdf, marker[anchor], index + anchor, lastStart - index + 1);
            if (found < 0) return -1;
            index = found - anchor;
            int matched = 0;
            while (matched < marker.Length && pdf[index + matched] == marker[matched]) matched++;
            if (matched == marker.Length) return index;
            index++;
        }
        return -1;
#endif
    }

#if !NET8_0_OR_GREATER
    private static bool IsAsciiLetter(byte value) => (uint)((value | 0x20) - 'a') <= 'z' - 'a';
#endif

    private static byte[] AsciiMarker(string marker) => System.Text.Encoding.ASCII.GetBytes(marker);

    private static int FindSecurityDictionaryEnd(PdfByteContentText pdf, int start, int limit, CancellationToken cancellationToken) {
        int depth = 0;
        for (int index = start; index + 1 < limit; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char current = pdf[index];
            char next = pdf[index + 1];
            if (current == '<' && next == '<') { depth++; index++; continue; }
            if (current == '>' && next == '>') {
                depth--;
                index++;
                if (depth == 0) return index + 1;
            }
        }
        return -1;
    }

    // Object numbers are unique keys, so sorting them alone gives the same order as sorting the
    // entries. An int per object stays off the large object heap far longer than an entry pair.
    private static SecurityObjectOrder OrderSecurityObjects(
        Dictionary<int, PdfIndirectObject> objects,
        CancellationToken cancellationToken) {
        var keys = new int[objects.Count];
        int index = 0;
        foreach (int key in objects.Keys) {
            cancellationToken.ThrowIfCancellationRequested();
            keys[index++] = key;
        }
        Array.Sort(keys);
        cancellationToken.ThrowIfCancellationRequested();
        return new SecurityObjectOrder(objects, keys);
    }

    /// <summary>Entries of an object map in ascending object number, read from the map while enumerated.</summary>
    private readonly struct SecurityObjectOrder {
        private readonly Dictionary<int, PdfIndirectObject> _objects;
        private readonly int[] _keys;

        internal SecurityObjectOrder(Dictionary<int, PdfIndirectObject> objects, int[] keys) {
            _objects = objects;
            _keys = keys;
        }

        public Enumerator GetEnumerator() => new(_objects, _keys);

        internal struct Enumerator {
            private readonly Dictionary<int, PdfIndirectObject> _objects;
            private readonly int[] _keys;
            private int _index;

            internal Enumerator(Dictionary<int, PdfIndirectObject> objects, int[] keys) {
                _objects = objects;
                _keys = keys;
                _index = -1;
            }

            public KeyValuePair<int, PdfIndirectObject> Current =>
                new(_keys[_index], _objects[_keys[_index]]);

            public bool MoveNext() => ++_index < _keys.Length;
        }
    }

    private static bool TrySkipRequiredWhitespace(string text, ref int index, CancellationToken cancellationToken = default) {
        int start = index;
        while (index < text.Length && char.IsWhiteSpace(text[index])) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            index++;
        }
        return index > start;
    }

    private static bool TrySkipRequiredWhitespace(PdfByteContentText pdf, ref int index, CancellationToken cancellationToken = default) {
        int start = index;
        while (index < pdf.Length && char.IsWhiteSpace((char)pdf[index])) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            index++;
        }
        return index > start;
    }

    private static bool TryReadNonNegativeInteger(PdfByteContentText pdf, ref int index, out int value, CancellationToken cancellationToken = default) {
        value = 0;
        int start = index;
        while (index < pdf.Length) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int digit = pdf[index] - '0';
            if ((uint)digit > 9U) break;
            if (value > (int.MaxValue - digit) / 10) {
                while (index < pdf.Length && pdf[index] >= '0' && pdf[index] <= '9') {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    index++;
                }
                return false;
            }

            value = (value * 10) + digit;
            index++;
        }

        return index > start;
    }

    private static bool TryReadNonNegativeInteger(string text, ref int index, out int value, CancellationToken cancellationToken = default) {
        value = 0;
        int start = index;
        while (index < text.Length) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int digit = text[index] - '0';
            if ((uint)digit > 9U) break;
            if (value > (int.MaxValue - digit) / 10) {
                while (index < text.Length && text[index] >= '0' && text[index] <= '9') {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    index++;
                }
                return false;
            }

            value = (value * 10) + digit;
            index++;
        }

        return index > start;
    }

    private static string? TryReadText(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            ResolveObject(objects, value) is PdfStringObj text &&
            !string.IsNullOrEmpty(text.Value)
            ? text.Value
            : null;
    }

    private static string? TryReadName(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            ResolveObject(objects, value) is PdfName name &&
            !string.IsNullOrEmpty(name.Name)
            ? name.Name
            : null;
    }

    private static string? TryReadNameOrText(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value)) {
            return null;
        }

        return ResolveObject(objects, value) switch {
            PdfName name when !string.IsNullOrEmpty(name.Name) => name.Name,
            PdfStringObj text when !string.IsNullOrEmpty(text.Value) => text.Value,
            _ => null
        };
    }

    private static IReadOnlyList<string> ReadNameOrTextArray(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key, CancellationToken cancellationToken) {
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value)) {
            return Array.Empty<string>();
        }

        PdfObject? resolved = ResolveObject(objects, value);
        if (resolved is PdfArray array) {
            var values = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < array.Items.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                string? item = ReadNameOrText(objects, array.Items[i]);
                if (!string.IsNullOrEmpty(item) && seen.Add(item!)) {
                    values.Add(item!);
                }
            }

            return values.Count == 0 ? Array.Empty<string>() : values.AsReadOnly();
        }

        string? scalar = ReadNameOrText(objects, resolved);
        return string.IsNullOrEmpty(scalar) ? Array.Empty<string>() : new[] { scalar! };
    }

    private static string? ReadNameOrText(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) {
        return ResolveObject(objects, value) switch {
            PdfName name when !string.IsNullOrEmpty(name.Name) => name.Name,
            PdfStringObj text when !string.IsNullOrEmpty(text.Value) => text.Value,
            _ => null
        };
    }

    private static string? TryReadName(PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            value is PdfName name &&
            !string.IsNullOrEmpty(name.Name)
            ? name.Name
            : null;
    }

    private static bool? TryReadBoolean(PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) && value is PdfBoolean boolean
            ? boolean.Value
            : null;
    }

    private static bool? TryReadBoolean(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            ResolveObject(objects, value) is PdfBoolean boolean
            ? boolean.Value
            : null;
    }

    private static int? TryReadInteger(PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) && value is PdfNumber number
            ? ToInteger(number)
            : null;
    }

    // The encryption dictionary the security handler uses: the trailer's /Encrypt object, or a dictionary written
    // directly in the trailer when there is no reference.
    private static PdfDictionary? ReadEncryptionDictionary(Dictionary<int, PdfIndirectObject> objects, string trailerRaw,
        PdfReference? encryptReference, PdfReadLimits limits, CancellationToken cancellationToken) =>
        encryptReference is null
            ? ReadDirectTrailerEncryptionDictionary(trailerRaw, limits, cancellationToken)
            : PdfObjectLookup.TryGet(objects, encryptReference, out PdfIndirectObject? encryptionObject)
                ? encryptionObject.Value as PdfDictionary
                : null;

    // The security handler reads the encryption dictionary with every reference chain resolved, so the reported values
    // resolve them too. Only these few entries of one dictionary are read this way, once per inspection.
    private static int? TryReadEncryptionInteger(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key, CancellationToken cancellationToken) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) && PdfObjectLookup.ResolveChainCancellable(objects, value, cancellationToken) is PdfNumber number
            ? ToInteger(number)
            : null;

    private static bool? TryReadEncryptionBoolean(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key, CancellationToken cancellationToken) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) && PdfObjectLookup.ResolveChainCancellable(objects, value, cancellationToken) is PdfBoolean boolean
            ? boolean.Value
            : null;

    private static int? TryReadPermissionMask(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, CancellationToken cancellationToken) =>
        dictionary.Items.TryGetValue("P", out PdfObject? value) && PdfObjectLookup.ResolveChainCancellable(objects, value, cancellationToken) is PdfNumber number
            ? ToPermissionMask(number)
            : null;

    private static int? TryReadPermissionMask(PdfDictionary dictionary) =>
        dictionary.Items.TryGetValue("P", out PdfObject? value) && value is PdfNumber number ? ToPermissionMask(number) : null;

    private static int? ToPermissionMask(PdfNumber number) {
        if (Math.Truncate(number.Value) != number.Value || number.Value < int.MinValue || number.Value > uint.MaxValue) {
            return null;
        }

        return number.Value > int.MaxValue
            ? unchecked((int)(uint)number.Value)
            : (int)number.Value;
    }

    private static int? TryReadInteger(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            ResolveObject(objects, value) is PdfNumber number
            ? ToInteger(number)
            : null;
    }

    private static int? ToInteger(PdfNumber number) {
        if (number.Value < int.MinValue ||
            number.Value > int.MaxValue ||
            Math.Truncate(number.Value) != number.Value) {
            return null;
        }

        return (int)number.Value;
    }

    private static bool TryReadByteRangeValues(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, out IReadOnlyList<long> values, CancellationToken cancellationToken) {
        values = Array.Empty<long>();
        if (!dictionary.Items.TryGetValue("ByteRange", out PdfObject? byteRangeObject) ||
            ResolveObject(objects, byteRangeObject) is not PdfArray byteRange) {
            return false;
        }

        var ranges = new List<long>(byteRange.Items.Count);
        for (int i = 0; i < byteRange.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(objects, byteRange.Items[i]) is PdfNumber number &&
                TryToInt64(number, out long value)) {
                ranges.Add(value);
            }
        }

        values = ranges.Count == 0 ? Array.Empty<long>() : ranges.AsReadOnly();
        return ranges.Count > 0;
    }

    private static bool TryToInt64(PdfNumber number, out long value) {
        value = 0;
        if (number.Value < long.MinValue ||
            number.Value > long.MaxValue ||
            Math.Truncate(number.Value) != number.Value) {
            return false;
        }

        value = (long)number.Value;
        return true;
    }

    private static int? TryReadContentsSizeBytes(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary) {
        return dictionary.Items.TryGetValue("Contents", out PdfObject? contentsObject) &&
            ResolveObject(objects, contentsObject) is PdfStringObj contents
            ? contents.RawBytes.Length
            : null;
    }

    private static byte[]? TryReadContentsBytes(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, CancellationToken cancellationToken) {
        if (!dictionary.Items.TryGetValue("Contents", out PdfObject? contentsObject) ||
            ResolveObject(objects, contentsObject) is not PdfStringObj contents) return null;
        byte[] source = contents.RawBytes;
        cancellationToken.ThrowIfCancellationRequested();
        var copy = new byte[source.Length];
        for (int offset = 0; offset < source.Length; offset += 65536) {
            cancellationToken.ThrowIfCancellationRequested();
            Buffer.BlockCopy(source, offset, copy, offset, Math.Min(65536, source.Length - offset));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return copy;
    }

    private static int? TryReadContentsEncodedSizeBytes(PdfDictionary dictionary) =>
        dictionary.Items.TryGetValue("Contents", out PdfObject? contentsObject) &&
        contentsObject is PdfStringObj contents
            ? contents.EncodedTokenLength
            : null;

    private static int TryReadReferenceCount(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("Reference", out PdfObject? referenceObject) ||
            ResolveObject(objects, referenceObject) is not PdfArray references) {
            return 0;
        }

        return references.Items.Count;
    }

    private sealed class SignatureFieldState {
        public SignatureFieldState(
            int fieldObjectNumber,
            string? fieldName,
            PdfSignatureFieldLockInfo? fieldLock,
            PdfSignatureSeedValueInfo? seedValue) {
            FieldObjectNumber = fieldObjectNumber;
            FieldName = fieldName;
            FieldLock = fieldLock;
            SeedValue = seedValue;
        }

        public int FieldObjectNumber { get; }

        public string? FieldName { get; }

        public PdfSignatureFieldLockInfo? FieldLock { get; }

        public PdfSignatureSeedValueInfo? SeedValue { get; }
    }
}
