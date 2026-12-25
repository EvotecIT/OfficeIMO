using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

public sealed partial class EmailStoreSession {
    private EmailStorePstVerificationReport VerifyPstConversion(EmailStorePstWriteReport writeReport,
        PstConversionMappingJournal mappings, EmailStorePstConversionOptions options,
        IList<EmailStoreDiagnostic> diagnostics, string? manifestStagingPath,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<EmailStoreSpecialFolderKind, string>? expectedFolderRoles = null) =>
        VerifyStagedPst(writeReport, mappings,
            options.VerificationOptions ?? CreatePrivateVerificationOptions(options.MaxNestedMessageDepth),
            options.MaxVerificationIssues, diagnostics, cancellationToken,
            (mapping, readOptions, token) => ReadStreamedItem(mapping.Source, readOptions, token), manifestStagingPath,
            expectedFolderRoles, new[] { _options });

    /// <summary>
    /// Reopens a staged PST and verifies each mapping against its captured fingerprint, its source item or both. A source
    /// reader can return null for an item that its source no longer provides.
    /// </summary>
    internal static EmailStorePstVerificationReport VerifyStagedPst(EmailStorePstWriteReport writeReport,
        PstConversionMappingJournal mappings, EmailSemanticComparisonOptions semanticOptions,
        int maxVerificationIssues, IList<EmailStoreDiagnostic> diagnostics,
        CancellationToken cancellationToken,
        Func<PstConversionItemMap, EmailStoreItemReadOptions, CancellationToken, EmailStoreItem?>? readSourceItem = null,
        string? manifestStagingPath = null,
        IReadOnlyDictionary<EmailStoreSpecialFolderKind, string>? expectedFolderRoles = null,
        IEnumerable<EmailStoreReaderOptions>? sourceReadBounds = null) {
        string destinationPath = writeReport.DestinationPath;
        var issues = new List<EmailStorePstVerificationIssue>();
        bool issuesTruncated = false;
        int matched = 0;
        int mismatched = 0;
        int failed = 0;
        string? manifestPath = null;
        using VerificationManifestWriter? manifest = VerificationManifestWriter.TryCreate(
            manifestStagingPath, overwrite: false, semanticOptions);
        int destinationEnumerationLimit = mappings.Count == int.MaxValue
            ? int.MaxValue
            : Math.Max(1, mappings.Count + 1);
        var readBounds = new[] { EmailStoreReaderOptions.Defaults }
            .Concat(sourceReadBounds ?? Enumerable.Empty<EmailStoreReaderOptions>()).ToArray();
        int nestedDepth = Math.Max(EmailStoreReaderOptions.Defaults.MaxNestedMessageDepth,
            semanticOptions.MaxEmbeddedMessageDepth);
        // Each stored payload is hashed once. The reader can also charge embedded
        // projections to each ancestor, so allow that bounded repeat accounting.
        long depthAllowance = nestedDepth + 1L;
        long stagedAttachmentAllowance =
            Math.Min(writeReport.BytesWritten, long.MaxValue / depthAllowance) * depthAllowance;
        using EmailStoreSession destination = EmailStoreSession.Open(destinationPath,
            new EmailStoreReaderOptions {
                MaxInputBytes = writeReport.BytesWritten,
                MaxFolderCount = (int)Math.Min(int.MaxValue - 1L,
                    Math.Max(EmailStoreReaderOptions.Defaults.MaxFolderCount, writeReport.FolderCount + 8L)),
                MaxItemCount = destinationEnumerationLimit,
                MaxPropertiesPerItem = readBounds.Max(bound => bound.MaxPropertiesPerItem),
                MaxDecodedPropertyBytesPerItem = readBounds.Max(bound => bound.MaxDecodedPropertyBytesPerItem),
                MaxAttachmentsPerItem = readBounds.Max(bound => bound.MaxAttachmentsPerItem),
                MaxAttachmentBytes = readBounds.Max(bound => bound.MaxAttachmentBytes),
                MaxTotalAttachmentBytes = Math.Max(stagedAttachmentAllowance, EmailStoreReaderOptions.Defaults.MaxTotalAttachmentBytes),
                RetainAttachmentContent = false,
                IncludeAssociatedItems = true,
                IncludeOrphanedItems = true,
                MaxNestedMessageDepth = nestedDepth
            }, cancellationToken);
        int failedFolderRoles = 0;
        if (expectedFolderRoles != null) {
            foreach (KeyValuePair<EmailStoreSpecialFolderKind, string> expected in expectedFolderRoles) {
                if (destination.FolderCatalog.TryGet(new EmailStoreFolderId(expected.Value), out EmailStoreFolderInfo? folder) &&
                    folder != null && folder.SpecialFolderKind == expected.Key &&
                    folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier) continue;
                failedFolderRoles++;
                diagnostics.Add(new EmailStoreDiagnostic("EMAIL_STORE_PST_VERIFY_FOLDER_ROLE",
                    "The staged destination did not reproduce the planned native " + expected.Key + " default-folder role.",
                    OfficeDiagnosticSeverity.Error, expected.Value));
            }
        }
        VerifyStagedCatalog(destination, mappings.Count, destinationEnumerationLimit, cancellationToken);
        var readOptions = new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.All,
            PreferStreamingAttachmentContent = true
        };

        foreach (PstConversionItemMap mapping in mappings.ReadAll()) {
            cancellationToken.ThrowIfCancellationRequested();
            string status;
            IReadOnlyList<EmailSemanticDifference> differences = Array.Empty<EmailSemanticDifference>();
            EmailSemanticComparisonReport? comparison = null;
            try {
                var destinationReference = new EmailStoreItemReference(
                    mapping.DestinationItemId, mapping.DestinationFolderId,
                    mapping.Source.IsAssociated, isOrphaned: false);
                EmailStoreItem destinationItem = destination.ReadItem(
                    destinationReference, readOptions, cancellationToken);
                if (mapping.SourceFingerprint == null && readSourceItem == null)
                    throw new InvalidDataException("The PST verification mapping has no source fingerprint.");
                bool isMatch = mapping.SourceFingerprint != null && EmailSemanticComparer.CreateFingerprint(
                    destinationItem.Document, semanticOptions, cancellationToken).Digest.SequenceEqual(mapping.SourceFingerprint);
                // Equal fingerprints need no source. Otherwise only the values tell what the PST writer added itself.
                if (!isMatch && readSourceItem?.Invoke(mapping, readOptions, cancellationToken) is EmailStoreItem sourceItem) {
                    comparison = PstWriterProjection.Compare(
                        sourceItem.Document, destinationItem.Document, semanticOptions, cancellationToken);
                    isMatch = comparison.IsMatch;
                }
                if (isMatch) {
                    matched++;
                    status = "MATCH";
                } else {
                    mismatched++;
                    status = "MISMATCH";
                    if (comparison != null) differences = comparison.Differences;
                    AddVerificationIssue(issues, ref issuesTruncated, maxVerificationIssues,
                        new EmailStorePstVerificationIssue(mapping.Source.Id.Value,
                            mapping.DestinationItemId, mapping.Source.IsAssociated,
                            "EMAIL_STORE_PST_VERIFY_MISMATCH", differences));
                }
            } catch (Exception exception) when (
                exception is InvalidDataException || exception is IOException ||
                exception is NotSupportedException || exception is KeyNotFoundException ||
                exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
                failed++;
                status = "FAILED";
                AddVerificationIssue(issues, ref issuesTruncated, maxVerificationIssues,
                    new EmailStorePstVerificationIssue(mapping.Source.Id.Value,
                        mapping.DestinationItemId, mapping.Source.IsAssociated,
                        "EMAIL_STORE_PST_VERIFY_ITEM_FAILED", Array.Empty<EmailSemanticDifference>()));
            }
            manifest?.Write(mapping.Ordinal, mapping.Source.IsAssociated,
                mapping.Source.IsOrphaned, status, comparison, differences);
        }

        ThrowIfStagedCatalogIncomplete(destination);
        if (manifest != null) manifestPath = manifest.Complete(
            mappings.Count, matched, mismatched, failed);
        if (mismatched > 0) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_VERIFY_MISMATCH",
                string.Concat(mismatched.ToString(CultureInfo.InvariantCulture),
                    " converted item(s) did not match the source semantic projection."),
                OfficeDiagnosticSeverity.Error, destinationPath));
        }
        if (failed > 0) {
            diagnostics.Add(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_VERIFY_FAILED",
                string.Concat(failed.ToString(CultureInfo.InvariantCulture),
                    " converted item(s) could not be reopened and verified."),
                OfficeDiagnosticSeverity.Error, destinationPath));
        }
        return new EmailStorePstVerificationReport(
            mappings.Count, matched, mismatched, failed,
            issues.AsReadOnly(), issuesTruncated, manifestPath, failedFolderRoles);
    }

    private static void VerifyStagedCatalog(EmailStoreSession destination, int expectedCount,
        int enumerationLimit, CancellationToken cancellationToken) {
        if (destination._backend is not PstStoreSessionBackend pst)
            throw new InvalidDataException("The staged destination is not a PST store.");
        int count = 0;
        var options = new EmailStoreEnumerationOptions {
            IncludeAssociatedItems = true,
            IncludeOrphanedItems = true,
            MaxItems = enumerationLimit
        };
        foreach (EmailStoreItemReference reference in pst.EnumerateVerificationItems(options, cancellationToken)) {
            if (reference.IsOrphaned)
                throw new InvalidDataException("A staged PST item is missing from its folder's contents table.");
            count++;
        }
        ThrowIfStagedCatalogIncomplete(destination);
        if (count != expectedCount)
            throw new InvalidDataException("The staged PST catalog does not contain exactly the written item count.");
    }

    private static void ThrowIfStagedCatalogIncomplete(EmailStoreSession destination) {
        EmailStoreDiagnostic? incomplete =
            destination.Diagnostics.FirstOrDefault(diagnostic => diagnostic.IndicatesIncompleteCatalog);
        if (incomplete != null)
            throw new InvalidDataException("The staged PST reported an incomplete catalog or read failure (" + incomplete.Code + ").");
    }

    internal static EmailSemanticComparisonOptions CreatePrivateVerificationOptions(int maximumDepth) {
        byte[] key = new byte[32];
        using (RandomNumberGenerator generator = RandomNumberGenerator.Create()) generator.GetBytes(key);
        try {
            return new EmailSemanticComparisonOptions {
                Profile = EmailSemanticComparisonProfile.Migration,
                DigestKey = key,
                MaxEmbeddedMessageDepth = maximumDepth
            };
        } finally {
            Array.Clear(key, 0, key.Length);
        }
    }

    private static void AddVerificationIssue(ICollection<EmailStorePstVerificationIssue> issues,
        ref bool truncated, int maximumIssues, EmailStorePstVerificationIssue issue) {
        if (issues.Count < maximumIssues) issues.Add(issue);
        else truncated = true;
    }

}
