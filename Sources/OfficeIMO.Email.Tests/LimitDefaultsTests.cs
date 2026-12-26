using System.Globalization;
using System.Reflection;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// Holds the default of every limit in one place. A default that drops makes working jobs fail, and one that grows removes a protection,
/// so a change here is a decision, not a side effect of a rename.
/// </summary>
public sealed class LimitDefaultsTests {
    private const string Expected = """
        ContentLineLoadOptions.MaxComponents = 100000
        ContentLineLoadOptions.MaxInputBytes = 16777216
        ContentLineLoadOptions.MaxNestingDepth = 32
        ContentLineLoadOptions.MaxProperties = 1000000
        ContentLineLoadOptions.MaxUnfoldedLineBytes = 16777216
        ContentLineSaveOptions.MaxOutputBytes = 16777216
        EmailArchiveAnalysisOptions.MaxDecodedPropertyBytes = 8388608
        EmailArchiveAnalysisOptions.MaxDiagnostics = 100
        EmailArchiveAnalysisOptions.MaxDistributionBuckets = 1000
        EmailArchiveAnalysisOptions.MaxDuplicateGroups = 100
        EmailArchiveAnalysisOptions.MaxItems = 10000
        EmailArchiveAnalysisOptions.MaxItemsPerDuplicateGroup = 100
        EmailArchiveAnalysisOptions.MaxLargeAttachments = 50
        EmailAttachmentExtractionOptions.MaxAttachmentBytes = 67108864
        EmailAttachmentExtractionOptions.MaxAttachments = 1000
        EmailAttachmentExtractionOptions.MaxNestedMessageDepth = 4
        EmailAttachmentExtractionOptions.MaxOutputBytes = 268435456
        EmailAuthenticationOptions.MaxHeaderFields = 2000
        EmailAuthenticationOptions.MaxKeyLookups = 32
        EmailAuthenticationOptions.MaxMessageBytes = 67108864
        EmailAuthenticationOptions.MaxSignatures = 16
        EmailAuthenticationOptions.MaxSignedHeaderFields = 128
        EmailCompositionOptions.MaxQuoteCharacters = 262144
        EmailCompositionOptions.MaxReferences = 100
        EmailContactReviewOptions.MaxContactBytes = 1048576
        EmailContactReviewOptions.MaxContacts = 1000
        EmailContactReviewOptions.MaxPropertiesPerCard = 1024
        EmailContactReviewOptions.MaxTotalBytes = 67108864
        EmailConversationGraphOptions.MaxDecodedPropertyBytes = 4194304
        EmailConversationGraphOptions.MaxEdges = 500000
        EmailConversationGraphOptions.MaxItems = 100000
        EmailConversationGraphOptions.MaxReferencesPerItem = 256
        EmailDataInspectionOptions.MaxHeadersInspected = 10000
        EmailDataInspectionOptions.MaxPreviewCharacters = 256
        EmailDataInspectionOptions.MaxSamples = 64
        EmailExplanationOptions.MaxAttachmentBytes = 33554432
        EmailExplanationOptions.MaxAttachments = 200
        EmailExplanationOptions.MaxAuthenticationHeaders = 50
        EmailExplanationOptions.MaxBodyCharacters = 1000000
        EmailExplanationOptions.MaxDeliveryHops = 100
        EmailExplanationOptions.MaxFindingsPerArea = 200
        EmailExplanationOptions.MaxLinks = 1000
        EmailItemImportOptions.MaxItems = 1000
        EmailItemImportOptions.MaxOutputBytes = 1073741824
        EmailLoadOptions.MaxAttachmentBytes = 134217728
        EmailLoadOptions.MaxAttachments = 10000
        EmailLoadOptions.MaxCompoundDirectoryEntries = 65536
        EmailLoadOptions.MaxDecodedPropertyBytes = 536870912
        EmailLoadOptions.MaxHeaderBytes = 1048576
        EmailLoadOptions.MaxHeaderCount = 10000
        EmailLoadOptions.MaxInputBytes = 268435456
        EmailLoadOptions.MaxMapiPropertyCount = 100000
        EmailLoadOptions.MaxMimeDepth = 64
        EmailLoadOptions.MaxNestedMessageDepth = 16
        EmailLoadOptions.MaxPartCount = 10000
        EmailLoadOptions.MaxTnefAttributeCount = 100000
        EmailLoadOptions.MaxTotalAttachmentBytes = 536870912
        EmailMailMergeOptions.MaxBodyCharacters = 16777216
        EmailMailboxLoadOptions.MaxInputBytes = 536870912
        EmailMailboxLoadOptions.MaxItems = 100000
        EmailMailboxSaveOptions.MaxOutputBytes = 1073741824
        EmailPortableContentOptions.MaxInputBytes = 16777216
        EmailPortableContentOptions.MaxItems = 1000
        EmailPortableContentOptions.MaxOutputBytes = 16777216
        EmailSaveOptions.MaxEmlxMetadataDepth = 32
        EmailSaveOptions.MaxEmlxMetadataProperties = 16384
        EmailSaveOptions.MaxNestedMessageDepth = 16
        EmailSaveOptions.MaxOutputBytes = 1073741824
        EmailSemanticComparisonOptions.MaxAttachmentBytes = 8589934592
        EmailSemanticComparisonOptions.MaxDifferences = 10000
        EmailSemanticComparisonOptions.MaxNestedMessageDepth = 32
        EmailSemanticComparisonOptions.MaxTotalAttachmentBytes = 68719476736
        EmailShareCopyOptions.MaxAttachmentBytes = 67108864
        EmailShareCopyOptions.MaxAttachments = 100
        EmailShareCopyOptions.MaxHeaders = 10000
        EmailShareCopyOptions.MaxRecipients = 1000
        EmailShareCopyOptions.MaxTextCharacters = 2097152
        EmailShareCopyOptions.MaxTotalAttachmentBytes = 268435456
        EmailStoreAssociatedDataOptions.MaxDecodedPropertyBytes = 16777216
        EmailStoreAssociatedDataOptions.MaxItems = 10000
        EmailStoreAssociatedDataOptions.MaxXmlBytes = 4194304
        EmailStoreExportOptions.MaxItems = 2147483647
        EmailStoreExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreFolderExportOptions.MaxItems = 2147483647
        EmailStoreFolderExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreItemReadOptions.MaxDecodedPropertyBytes = none
        EmailStoreMailDirectoryExportOptions.MaxItems = 2147483647
        EmailStoreMailDirectoryExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreMboxExportOptions.MaxItems = 2147483647
        EmailStoreMboxExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstCompactionOptions.MaxItems = 1000000
        EmailStorePstCompactionOptions.MaxNestedMessageDepth = 32
        EmailStorePstCompactionOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstCompactionOptions.MaxVerificationIssues = 1000
        EmailStorePstExportOptions.MaxItems = 2147483647
        EmailStorePstExportOptions.MaxNestedMessageDepth = 32
        EmailStorePstExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstExportOptions.MaxVerificationIssues = 1000
        EmailStorePstMergeOptions.MaxDiagnostics = 10000
        EmailStorePstMergeOptions.MaxFolders = 100000
        EmailStorePstMergeOptions.MaxItems = 2147483647
        EmailStorePstMergeOptions.MaxNestedMessageDepth = 32
        EmailStorePstMergeOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstMergeOptions.MaxRetries = 2
        EmailStorePstMutationOptions.MaxFolders = 100000
        EmailStorePstMutationOptions.MaxItems = 1000000
        EmailStorePstMutationOptions.MaxNestedMessageDepth = 32
        EmailStorePstMutationOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstMutationOptions.MaxVerificationIssues = 1000
        EmailStorePstSplitOptions.MaxEstimatedBytesPerPart = 3500000000
        EmailStorePstSplitOptions.MaxNestedMessageDepth = 32
        EmailStorePstSplitOptions.MaxOutputBytes = 9223372036854775807
        EmailStorePstSplitOptions.MaxParts = 1000
        EmailStorePstSplitOptions.MaxVerificationIssues = 1000
        EmailStorePstWriterOptions.MaxDiagnostics = 10000
        EmailStorePstWriterOptions.MaxFolders = 100000
        EmailStorePstWriterOptions.MaxItems = 2147483647
        EmailStorePstWriterOptions.MaxNestedMessageDepth = 32
        EmailStorePstWriterOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreReaderOptions.MaxArchiveDecodedBytes = 8589934592
        EmailStoreReaderOptions.MaxArchiveEntries = 500000
        EmailStoreReaderOptions.MaxArchiveEntryBytes = 536870912
        EmailStoreReaderOptions.MaxAttachmentBytes = 536870912
        EmailStoreReaderOptions.MaxAttachments = 10000
        EmailStoreReaderOptions.MaxBTreeDepth = 32
        EmailStoreReaderOptions.MaxDecodedPropertyBytes = 134217728
        EmailStoreReaderOptions.MaxDecodedTableBytes = 8589934592
        EmailStoreReaderOptions.MaxDirectoryDepth = 64
        EmailStoreReaderOptions.MaxDirectoryEntryCount = 2000000
        EmailStoreReaderOptions.MaxDirectoryFileCount = 1000000
        EmailStoreReaderOptions.MaxFolders = 100000
        EmailStoreReaderOptions.MaxInputBytes = 1099511627776
        EmailStoreReaderOptions.MaxItems = 1000000
        EmailStoreReaderOptions.MaxMessageBytes = 268435456
        EmailStoreReaderOptions.MaxNestedMessageDepth = 16
        EmailStoreReaderOptions.MaxNodeCount = 25000000
        EmailStoreReaderOptions.MaxPropertiesPerItem = 16384
        EmailStoreReaderOptions.MaxTotalAttachmentBytes = 4294967296
        EmailStoreReaderOptions.MaxXmlCharactersPerItem = 67108864
        EmailStoreRecoveryExportOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreRecoveryOptions.MaxItemsScanned = 1000000
        EmailStoreRecoveryOptions.MaxRecoveredItems = 10000
        EmailStoreReminderQueryOptions.MaxDecodedPropertyBytes = 4194304
        EmailStoreReminderQueryOptions.MaxItemsScanned = 1000000
        EmailStoreReminderQueryOptions.MaxResults = 100000
        EmailStoreSalvageOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreSalvageOptions.MaxRecoveredItems = 10000
        EmailStoreThunderbirdMigrationOptions.MaxItems = 1000000
        EmailStoreThunderbirdMigrationOptions.MaxOutputBytes = 9223372036854775807
        EmailStoreValidationOptions.MaxItems = 100000
        EmailStoreValidationOptions.MaxStructuralBlocks = 100000
        EmailStoreValidationOptions.MaxStructuralBytes = 1073741824
        EmailStoreValidationOptions.MaxStructuralPages = 100000
        FastTransferLoadOptions.MaxEntries = 100000
        FastTransferLoadOptions.MaxInputBytes = 134217728
        FastTransferLoadOptions.MaxMultiValueElements = 100000
        FastTransferLoadOptions.MaxNestedMessageDepth = 16
        FastTransferLoadOptions.MaxValueBytes = 67108864
        IcsOccurrenceExpansionOptions.MaxCandidates = 1000000
        IcsOccurrenceExpansionOptions.MaxOccurrences = 1000
        OfflineAddressBookEnumerationOptions.MaxEntries = 2147483647
        OfflineAddressBookIdentityIndexOptions.MaxEntries = 250000
        OfflineAddressBookIdentityIndexOptions.MaxIdentitiesPerEntry = 128
        OfflineAddressBookIdentityResolutionOptions.MaxCandidates = 32
        OfflineAddressBookReaderOptions.MaxBinaryBytes = 16777216
        OfflineAddressBookReaderOptions.MaxDeclaredEntries = 100000000
        OfflineAddressBookReaderOptions.MaxDirectoryDepth = 16
        OfflineAddressBookReaderOptions.MaxDirectoryEntries = 100000
        OfflineAddressBookReaderOptions.MaxDiscoveredFiles = 4096
        OfflineAddressBookReaderOptions.MaxInputBytes = 68719476736
        OfflineAddressBookReaderOptions.MaxMetadataBytes = 8388608
        OfflineAddressBookReaderOptions.MaxPropertiesPerTable = 4096
        OfflineAddressBookReaderOptions.MaxRecordBytes = 16777216
        OfflineAddressBookReaderOptions.MaxStringBytes = 4194304
        OfflineAddressBookReaderOptions.MaxValuesPerProperty = 100000
        OfflineAddressBookValidationOptions.MaxChecksumBytesPerFile = 68719476736
        OfflineAddressBookValidationOptions.MaxEntriesPerAddressList = 2147483647
        OutlookRecurrenceExpansionOptions.MaxCandidateDays = 1000000
        OutlookRecurrenceExpansionOptions.MaxOccurrences = 1000
        OutlookRecurrenceIcsExportOptions.MaxOutputBytes = 1073741824
        ThunderbirdSummaryLoadOptions.MaxAtoms = 4000000
        ThunderbirdSummaryLoadOptions.MaxCellsPerRow = 512
        ThunderbirdSummaryLoadOptions.MaxDiagnostics = 1000
        ThunderbirdSummaryLoadOptions.MaxInputBytes = 536870912
        ThunderbirdSummaryLoadOptions.MaxRows = 2000000
        ThunderbirdSummaryLoadOptions.MaxTables = 10000
        ThunderbirdSummaryLoadOptions.MaxValueBytes = 1048576
        """;

    [Fact]
    public void LimitsKeepTheirDefaults() => Assert.Equal(
        Expected.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries), ReadDefaults());

    private static string[] ReadDefaults() => typeof(EmailDocument).Assembly.GetExportedTypes()
        .Where(type => type.IsClass && !type.IsAbstract && type.Name.EndsWith("Options", StringComparison.Ordinal) &&
            type.GetConstructor(Type.EmptyTypes) != null)
        .SelectMany(type => {
            object options = Activator.CreateInstance(type)!;
            return type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                .Where(property => property.Name.StartsWith("Max", StringComparison.Ordinal))
                .Select(property => type.Name + "." + property.Name + " = " +
                    (Convert.ToString(property.GetValue(options), CultureInfo.InvariantCulture) is { Length: > 0 } value ? value : "none"));
        })
        .OrderBy(line => line, StringComparer.Ordinal)
        .ToArray();
}
