using OfficeIMO.Core.Internal;
namespace OfficeIMO.Pdf;

/// <summary>
/// Append-only PDF update helpers for changes that can be represented as a new incremental revision.
/// </summary>
internal static partial class PdfIncrementalUpdater {
    /// <summary>
    /// Analyzes append-only mutation support for a PDF byte array.
    /// </summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(byte[] pdf) {
        return AnalyzeAppendOnlyMutation(pdf, null);
    }

    /// <summary>Analyzes append-only mutation support using optional password and parsing settings.</summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(byte[] pdf, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(pdf, nameof(pdf));
        return AnalyzeAppendOnlyMutation(PdfSyntax.ReadDocumentSecurityInfo(pdf, readOptions, cancellationToken: cancellationToken));
    }

    /// <summary>
    /// Analyzes append-only mutation support from already-read PDF security and revision markers.
    /// </summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(PdfDocumentSecurityInfo security) {
        Guard.NotNull(security, nameof(security));
        return BuildAppendOnlyMutationReport(security, fieldNames: null);
    }

    internal static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(PdfDocumentSecurityInfo security, IEnumerable<string>? fieldNames) {
        Guard.NotNull(security, nameof(security));
        return BuildAppendOnlyMutationReport(security, fieldNames);
    }

    /// <summary>Analyzes append-only mutation support for a readable PDF stream.</summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(Stream input) {
        return AnalyzeAppendOnlyMutation(input, null);
    }

    /// <summary>Analyzes append-only mutation support for a readable PDF stream with caller-selected read limits.</summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(Stream input, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(input, readOptions, cancellationToken);
        return AnalyzeAppendOnlyMutation(source.Bytes, source.Options, cancellationToken);
    }

    /// <summary>Analyzes append-only mutation support for a PDF file.</summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(string inputPath) {
        return AnalyzeAppendOnlyMutation(inputPath, null);
    }

    /// <summary>Analyzes append-only mutation support for a PDF file with caller-selected read limits.</summary>
    public static PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(string inputPath, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(inputPath, readOptions, cancellationToken);
        return AnalyzeAppendOnlyMutation(source.Bytes, source.Options, cancellationToken);
    }

    /// <summary>
    /// Appends a metadata-only revision to a PDF byte array without rewriting the existing bytes.
    /// </summary>
    public static byte[] UpdateMetadata(
        byte[] pdf,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        PdfLoadOptions? readOptions = null,
        bool createXmpMetadata = false, CancellationToken cancellationToken = default) {
        return UpdateMetadataCore(
            pdf,
            title,
            author,
            subject,
            keywords,
            readOptions,
            createXmpMetadata,
            PdfMutationOperation.UpdateMetadata, cancellationToken);
    }

    /// <summary>
    /// Appends one revision that synchronizes the document Info dictionary and XMP metadata without
    /// rewriting the existing byte prefix.
    /// </summary>
    public static byte[] SynchronizeMetadata(
        byte[] pdf,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        PdfLoadOptions? readOptions = null,
        bool createXmpMetadata = true, CancellationToken cancellationToken = default) {
        return UpdateMetadataCore(
            pdf,
            title,
            author,
            subject,
            keywords,
            readOptions,
            createXmpMetadata,
            PdfMutationOperation.SynchronizeMetadata, cancellationToken);
    }

    private static byte[] UpdateMetadataCore(
        byte[] pdf,
        string? title,
        string? author,
        string? subject,
        string? keywords,
        PdfLoadOptions? readOptions,
        bool createXmpMetadata,
        PdfMutationOperation operation, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(pdf, nameof(pdf));
        _ = PdfMutationPlanner.RequireAppendOnly(pdf, operation, readOptions, cancellationToken: cancellationToken);

        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(pdf, readOptions, cancellationToken: cancellationToken);

        var (objects, trailerRaw) = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken);
        if (!security.RootObjectNumber.HasValue) {
            throw new InvalidOperationException("PDF root catalog reference is required for an incremental metadata update.");
        }

        if (!security.LastStartXrefOffset.HasValue) {
            throw new InvalidOperationException("PDF startxref offset is required for an incremental metadata update.");
        }

        PdfDocumentInfo documentInfo = PdfInspector.Inspect(pdf, PdfReadDocument.Open(pdf, readOptions, cancellationToken), cancellationToken);
        PdfDocumentProperties existing = documentInfo.Properties;
        PdfXmpMetadataInfo? existingXmp = documentInfo.XmpMetadata;
        var updated = new PdfDocumentProperties {
            Title = title ?? existing.Title ?? existingXmp?.Title,
            Author = author ?? existing.Author ?? existingXmp?.Creator,
            Subject = subject ?? existing.Subject ?? existingXmp?.Description,
            Keywords = keywords ?? existing.Keywords ?? existingXmp?.Keywords,
            TrappingStatus = existing.TrappingStatus,
            PdfXVersion = existing.PdfXVersion,
            PdfXConformance = existing.PdfXConformance
        };
        updated.CopySourceDatesFrom(existing);

        int newInfoObjectNumber = objects.Count == 0 ? 1 : objects.Keys.Max() + 1;
        objects[newInfoObjectNumber] = new PdfIndirectObject(newInfoObjectNumber, 0, PdfInfoDictionaryBuilder.BuildDictionary(updated));
        var changedObjectNumbers = new List<int> { newInfoObjectNumber };
        SynchronizeXmpMetadata(objects, security, existingXmp, updated, createXmpMetadata, changedObjectNumbers);
        PdfStandardSecurityHandler? encryptionHandler = null;
        if (security.HasEncryption &&
            !PdfSyntax.TryCreateDecryptor(objects, trailerRaw, readOptions, out encryptionHandler, cancellationToken)) {
            throw new PdfUnsupportedEncryptionException("PDF encryption context could not be created for the incremental update.");
        }

        return PdfIncrementalObjectWriter.Append(
            pdf,
            objects,
            security,
            trailerRaw,
            changedObjectNumbers: changedObjectNumbers,
            infoObjectNumberOverride: newInfoObjectNumber,
            encryptionHandler: encryptionHandler,
            cancellationToken: cancellationToken);
    }

    /// <summary>Appends a metadata-only revision to a PDF stream.</summary>
    public static byte[] UpdateMetadata(
        Stream input,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        PdfLoadOptions? readOptions = null,
        bool createXmpMetadata = false, CancellationToken cancellationToken = default) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(input, readOptions, cancellationToken);
        return UpdateMetadata(source.Bytes, title, author, subject, keywords, source.Options, createXmpMetadata, cancellationToken);
    }

    /// <summary>Appends a metadata-only revision to a PDF file and writes the result to <paramref name="outputPath"/>.</summary>
    public static void UpdateMetadata(
        string inputPath,
        string outputPath,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        PdfLoadOptions? readOptions = null,
        bool createXmpMetadata = false, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNullOrWhiteSpace(outputPath, nameof(outputPath));
        PdfDocumentSource source = PdfDocumentSource.FromPath(inputPath, readOptions, cancellationToken);
        byte[] output = UpdateMetadata(source.Bytes, title, author, subject, keywords, source.Options, createXmpMetadata, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.Write(outputPath, stream => OfficeStreamWriter.CopyBytes(stream, output, cancellationToken), cancellationToken);
    }

    private static void SynchronizeXmpMetadata(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDocumentSecurityInfo security,
        PdfXmpMetadataInfo? existingXmp,
        PdfDocumentProperties updated,
        bool createXmpMetadata,
        List<int> changedObjectNumbers) {
        if (!security.RootObjectNumber.HasValue ||
            !objects.TryGetValue(security.RootObjectNumber.Value, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog) {
            throw new InvalidOperationException("PDF root catalog dictionary is required for XMP metadata synchronization.");
        }

        PdfReference? metadataReference = catalog.Get<PdfReference>("Metadata");
        if (metadataReference is null && !createXmpMetadata) {
            return;
        }

        byte[] xml;
        PdfDictionary streamDictionary;
        int metadataObjectNumber;
        int metadataGeneration;
        if (metadataReference is not null) {
            if (!TryGetPreservableXmpMetadata(
                    objects,
                    metadataReference,
                    existingXmp,
                    out PdfIndirectObject? metadataObject,
                    out PdfStream? metadataStream)) {
                if (!PdfObjectLookup.TryGet(objects, metadataReference, out PdfIndirectObject? referencedObject) ||
                    referencedObject.Value is not PdfStream) {
                    throw new InvalidOperationException("The existing XMP metadata reference does not resolve to a readable stream.");
                }
                throw new InvalidOperationException("The existing XMP metadata stream cannot be decoded and preserved safely.");
            }

            xml = PdfXmpMetadataSynchronizer.Synchronize(existingXmp!.RawXml!, updated);
            streamDictionary = PdfXmpMetadataSynchronizer.CloneUnfilteredMetadataDictionary(metadataStream!.Dictionary);
            metadataObjectNumber = metadataObject!.ObjectNumber;
            metadataGeneration = metadataObject.Generation;
        } else {
            xml = PdfXmpMetadataBuilder.Build(updated.Title, updated.Author, updated.Subject, updated.Keywords);
            streamDictionary = new PdfDictionary();
            streamDictionary.Items["Type"] = new PdfName("Metadata");
            streamDictionary.Items["Subtype"] = new PdfName("XML");
            metadataObjectNumber = objects.Count == 0 ? 1 : objects.Keys.Max() + 1;
            metadataGeneration = 0;
            catalog.Items["Metadata"] = new PdfReference(metadataObjectNumber, metadataGeneration);
            changedObjectNumbers.Add(catalogObject.ObjectNumber);
        }

        objects[metadataObjectNumber] = new PdfIndirectObject(
            metadataObjectNumber,
            metadataGeneration,
            new PdfStream(streamDictionary, xml));
        changedObjectNumbers.Add(metadataObjectNumber);
    }

    internal static bool CanPreserveXmpMetadataAppendOnly(byte[] pdf, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(pdf, readOptions, cancellationToken: cancellationToken);
        if (!security.RootObjectNumber.HasValue) return false;
        var (objects, _) = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken);
        if (!objects.TryGetValue(security.RootObjectNumber.Value, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog) return false;
        PdfReference? metadataReference = catalog.Get<PdfReference>("Metadata");
        if (metadataReference is null) return true;
        PdfXmpMetadataInfo? existingXmp = PdfInspector.Inspect(pdf, PdfReadDocument.Open(pdf, readOptions, cancellationToken), cancellationToken).XmpMetadata;
        return TryGetPreservableXmpMetadata(objects, metadataReference, existingXmp, out _, out _);
    }

    private static bool TryGetPreservableXmpMetadata(
        Dictionary<int, PdfIndirectObject> objects,
        PdfReference metadataReference,
        PdfXmpMetadataInfo? existingXmp,
        out PdfIndirectObject? metadataObject,
        out PdfStream? metadataStream) {
        metadataStream = null;
        if (!PdfObjectLookup.TryGet(objects, metadataReference, out metadataObject) ||
            metadataObject.Value is not PdfStream stream) return false;
        if (existingXmp is null || existingXmp.RawXml is null || !existingXmp.IsWellFormedXml || existingXmp.HasUnsupportedFilters) return false;
        metadataStream = stream;
        return true;
    }

    private static PdfAppendOnlyMutationReport BuildAppendOnlyMutationReport(PdfDocumentSecurityInfo security, IEnumerable<string>? fieldNames) {
        var commonBlockers = new List<string>();
        var metadataBlockers = new List<string>();
        var formBlockers = new List<string>();
        var signaturePreparationBlockers = new List<string>();
        var longTermValidationBlockers = new List<string>();
        var annotationBlockers = new List<string>();
        var pageAttributeBlockers = new List<string>();
        var warnings = new List<string>();
        if (security.HasEncryption && !security.HasOwnerAuthorization) {
            commonBlockers.Add("Encrypted");
        }

        bool hasSignatureContent = security.SignatureFieldCount > 0 || security.SignatureCount > 0 || security.HasByteRange;
        // Reader-extension (UR/UR3) signatures cover the original bytes and grant viewers the
        // listed rights for later revisions. A form value revision stays within a /Form /FillIn
        // grant; every other append-only change would exceed the rights and stays blocked.
        bool usageRightsFormFillIn = AllowsUsageRightsFormFillIn(security);
        if (security.HasUsageRights) {
            commonBlockers.Add("UsageRights");
        }

        if (!security.RootObjectNumber.HasValue) {
            commonBlockers.Add("MissingRoot");
        }

        if (!security.LastStartXrefOffset.HasValue) {
            commonBlockers.Add("missing-start-xref");
        }

        metadataBlockers.AddRange(commonBlockers);
        formBlockers.AddRange(usageRightsFormFillIn
            ? commonBlockers.Where(static blocker => blocker != "UsageRights")
            : commonBlockers);
        signaturePreparationBlockers.AddRange(commonBlockers);
        longTermValidationBlockers.AddRange(commonBlockers);
        pageAttributeBlockers.AddRange(commonBlockers.Where(static blocker => blocker != "Encrypted"));
        if (security.HasEncryption && !security.HasOwnerAuthorization && security.AllowsDocumentAssembly != true) {
            pageAttributeBlockers.Add("PageAssemblyPermission");
        }
        annotationBlockers.AddRange(commonBlockers.Where(static blocker => blocker != "Encrypted"));
        if (security.HasEncryption &&
            !security.HasOwnerAuthorization &&
            security.AllowsAnnotationChanges != true &&
            security.AllowsModification != true) {
            annotationBlockers.Add("AnnotationPermission");
        }
        // Besides fields, a lock can limit changes to the whole document, with the levels of a certification.
        int? lockPermission = security.Signatures.Min(static signature => signature.FieldLock?.Permission);
        bool blockedBySignatureFieldLock = lockPermission == 1 || HasBlockingSignatureFieldLock(security, fieldNames);
        if (lockPermission.HasValue) {
            pageAttributeBlockers.Add("SignatureFieldLock");
            if (lockPermission < 3) annotationBlockers.Add("SignatureFieldLock");
        }

        if (hasSignatureContent) {
            metadataBlockers.Add("Signed");
            if (usageRightsFormFillIn) {
                warnings.Add("UsageRightsFormFillIn");
            } else if (!CanAppendFormFieldsWithDocMDP(security, null)) {
                formBlockers.Add("Signed");
            } else {
                warnings.Add("SignedDocMDPFormFill");
            }

            if (!security.HasDocMdpPermissions && !usageRightsFormFillIn) {
                warnings.Add("SignedApprovalAnnotationChange");
            }
        }

        if (!hasSignatureContent) {
            longTermValidationBlockers.Add("Unsigned");
        }

        if (security.HasDocMdpPermissions) {
            metadataBlockers.Add("DocMDP");
            // None of the DocMDP permission levels permit page rotation or boundary changes.
            pageAttributeBlockers.Add("DocMDP");
            if (!CanAppendFormFieldsWithDocMDP(security, null)) {
                formBlockers.Add("DocMDP");
            } else {
                warnings.Add("DocMDPAllowsFormFill");
            }

            warnings.Add("DocMDPDssMaintenance");
            if (security.DocMdpPermissionLevel == 3) {
                warnings.Add("DocMDPAllowsAnnotations");
            } else {
                annotationBlockers.Add("DocMDP");
            }
        }

        if (blockedBySignatureFieldLock) {
            formBlockers.Add("SignatureFieldLock");
        }

        if (security.HasIncrementalUpdates) {
            warnings.Add("ExistingIncrementalRevisions");
        }

        if (security.AcroFormAppendOnly) {
            warnings.Add("acro-form-append-only");
        }

        var supported = new List<string>();
        if (metadataBlockers.Count == 0) {
            supported.Add("Metadata");
        }

        if (formBlockers.Count == 0) {
            supported.Add("FormFill");
        }

        if (longTermValidationBlockers.Count == 0) {
            supported.Add("LongTermValidation");
        }

        if (annotationBlockers.Count == 0) {
            supported.Add("Annotations");
        }

        if (pageAttributeBlockers.Count == 0) {
            supported.Add("PageAttributes");
            if (hasSignatureContent) warnings.Add("SignedApprovalPageAttributeChange");
        }

        if (security.HasDocMdpPermissions && !CanAppendFormFieldsWithDocMDP(security, null)) {
            signaturePreparationBlockers.Add("DocMDP");
        } else if (blockedBySignatureFieldLock) {
            signaturePreparationBlockers.Add("SignatureFieldLock");
        } else if (hasSignatureContent && !usageRightsFormFillIn) {
            warnings.Add("SignedAdditionalSignature");
        }

        bool canPrepareSignature = signaturePreparationBlockers.Count == 0;
        if (canPrepareSignature) {
            supported.Add("SignaturePrepare");
        }

        var blocked = new List<string>();
        if (metadataBlockers.Count > 0) {
            blocked.Add("Metadata");
        }

        if (formBlockers.Count > 0) {
            blocked.Add("FormFill");
        }

        if (!canPrepareSignature) {
            blocked.Add("SignaturePrepare");
        }

        if (longTermValidationBlockers.Count > 0) {
            blocked.Add("LongTermValidation");
        }

        if (annotationBlockers.Count > 0) {
            blocked.Add("Annotations");
        }

        blocked.Add("PageTree");
        if (pageAttributeBlockers.Count > 0) {
            blocked.Add("PageAttributes");
        }
        blocked.Add("Attachments");

        var blockers = metadataBlockers
            .Concat(formBlockers)
            .Distinct(StringComparer.Ordinal)
            .ToArray();

        return new PdfAppendOnlyMutationReport(
            security,
            supported.AsReadOnly(),
            blocked.AsReadOnly(),
            blockers,
            warnings.Distinct(StringComparer.Ordinal).ToArray());
    }

    internal static bool AllowsUsageRightsFormFillIn(PdfDocumentSecurityInfo security) =>
        security.HasOnlyUsageRightsSignatures && security.UsageRightsAllowFormFillIn;

    private static bool CanAppendFormFieldsWithDocMDP(PdfDocumentSecurityInfo security, IEnumerable<string>? fieldNames) {
        if (!security.HasDocMdpPermissions ||
            !security.DocMdpPermissionLevel.HasValue ||
            security.DocMdpPermissionLevel.Value < 2 ||
            security.DocMdpPermissionLevel.Value > 3) {
            return false;
        }

        if (fieldNames is null) {
            return !security.Signatures.Any(static signature => LocksEveryField(signature.FieldLock));
        }

        return GetFirstLockedFormFieldName(security, fieldNames) is null;
    }

    private static bool HasBlockingSignatureFieldLock(PdfDocumentSecurityInfo security, IEnumerable<string>? fieldNames) {
        HashSet<string>? requestedFields = fieldNames is null
            ? null
            : new HashSet<string>(fieldNames.Where(static field => !string.IsNullOrWhiteSpace(field)), StringComparer.Ordinal);
        foreach (PdfSignatureInfo signature in security.Signatures) {
            PdfSignatureFieldLockInfo? fieldLock = signature.FieldLock;
            if (fieldLock is null) {
                continue;
            }

            if (requestedFields is null) {
                return true;
            }

            if (fieldLock.LocksAllFields) {
                return true;
            }

            if (fieldLock.LocksIncludedFields &&
                fieldLock.Fields.Any(lockedField => requestedFields.Any(requestedField => FieldNamesOverlap(lockedField, requestedField)))) {
                return true;
            }

            if (fieldLock.LocksAllExceptListedFields &&
                requestedFields.Any(requestedField => !fieldLock.Fields.Any(excludedField => FieldNamesOverlap(excludedField, requestedField)))) {
                return true;
            }
        }

        return false;
    }

    private static bool FieldNamesOverlap(string lockFieldName, string requestedFieldName) {
        if (string.IsNullOrWhiteSpace(lockFieldName) ||
            string.IsNullOrWhiteSpace(requestedFieldName)) {
            return false;
        }

        return string.Equals(lockFieldName, requestedFieldName, StringComparison.Ordinal) ||
            requestedFieldName.StartsWith(lockFieldName + ".", StringComparison.Ordinal) ||
            lockFieldName.StartsWith(requestedFieldName + ".", StringComparison.Ordinal);
    }

    private static string? GetFirstLockedFormFieldName(PdfDocumentSecurityInfo security, IEnumerable<string> fieldNames) {
        var requested = new HashSet<string>(fieldNames, StringComparer.Ordinal);
        if (requested.Count == 0) {
            return null;
        }

        foreach (PdfSignatureInfo signature in security.Signatures) {
            PdfSignatureFieldLockInfo? fieldLock = signature.FieldLock;
            if (fieldLock is null) {
                continue;
            }

            foreach (string fieldName in requested) {
                if (IsFieldLocked(fieldLock, fieldName)) {
                    return fieldName;
                }
            }
        }

        return null;
    }

    private static bool IsFieldLocked(PdfSignatureFieldLockInfo fieldLock, string fieldName) {
        if (fieldLock.LocksAllFields) {
            return true;
        }

        bool listed = fieldLock.Fields.Any(lockedField => FieldNamesOverlap(lockedField, fieldName));
        if (fieldLock.LocksIncludedFields) {
            return listed;
        }

        if (fieldLock.LocksAllExceptListedFields) {
            return !listed;
        }

        return false;
    }

    private static bool LocksEveryField(PdfSignatureFieldLockInfo? fieldLock) {
        return fieldLock is not null &&
            (fieldLock.LocksAllFields ||
            (fieldLock.LocksAllExceptListedFields && fieldLock.Fields.Count == 0));
    }

}
