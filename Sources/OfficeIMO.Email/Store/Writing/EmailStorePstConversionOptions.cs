using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for converting a supported mailbox store into a new Unicode PST.</summary>
/// <remarks>
/// Under <see cref="OfficeLossPolicy.Fail"/> any fidelity warning or error blocks completion, and with
/// <see cref="VerifyAfterWrite"/> the destination changes only after the staged PST passes semantic verification.
/// <see cref="OfficeOutputOptions.FileConflict"/> covers the PST and its verification manifest.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the PST file and has no limit by default. Progress counts inspected items
/// and never carries message content.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstConversionOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstConversionOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Whether unreadable items are reported and skipped instead of stopping the conversion. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Whether folder-associated information items are copied.</summary>
    public bool IncludeAssociatedItems { get; set; }

    /// <summary>Whether items recovered from source indexes but absent from contents tables are copied.</summary>
    public bool IncludeOrphanedItems { get; set; }

    /// <summary>Whether search-folder results are copied as static folders and items. They repeat items of other folders. Defaults to false.</summary>
    public bool IncludeSearchFolders { get; set; }

    /// <summary>Maximum source items inspected by one conversion. There is no limit by default.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Maximum embedded-message nesting depth written. Defaults to 32.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;

    /// <summary>Optional destination display name. The source display name is used when null.</summary>
    public string? DisplayName { get; set; }

    /// <summary>Whether the completed PST is reopened and compared item by item. Defaults to true.</summary>
    public bool VerifyAfterWrite { get; set; } = true;

    /// <summary>
    /// Optional semantic policy. Null uses a migration profile with a one-time HMAC key, so report fingerprints cannot be
    /// correlated outside the conversion run.
    /// </summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }

    /// <summary>
    /// Optional path for an aggregate TSV manifest containing ordinals, statuses, keyed source/destination
    /// fingerprints, an aggregate digest, and keyed difference-path tokens. Message subjects, addresses, content,
    /// filenames, and store identifiers are never written. Supply a keyed <see cref="VerificationOptions"/> policy
    /// to make the manifest reproducible; the default one-time key intentionally prevents cross-run correlation.
    /// </summary>
    public string? VerificationManifestPath { get; set; }

    /// <summary>Maximum mismatch and failure details retained in memory. Defaults to 1,000.</summary>
    public int MaxVerificationIssues { get; set; } = 1_000;

    /// <summary>Optional durable checkpoint. An existing checkpoint resumes the exact bound source migration.</summary>
    public string? CheckpointPath { get; set; }

    /// <summary>Inspected source items between atomic migration checkpoints. Defaults to 1,000.</summary>
    public int CheckpointIntervalItems { get; set; } = 1_000;

    /// <summary>What happens to incomplete writer state after cancellation or failure.</summary>
    public EmailStorePartialResultPolicy PartialResultPolicy { get; set; } = EmailStorePartialResultPolicy.RetainResumableState;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstConversionOptions Clone() => (EmailStorePstConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStorePstConversionOptions {
            ContinueOnError = ContinueOnError,
            IncludeAssociatedItems = IncludeAssociatedItems,
            IncludeOrphanedItems = IncludeOrphanedItems,
            IncludeSearchFolders = IncludeSearchFolders,
            MaxItems = MaxItems,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            DisplayName = DisplayName,
            VerifyAfterWrite = VerifyAfterWrite,
            VerificationOptions = VerificationOptions?.Copy(),
            VerificationManifestPath = VerificationManifestPath,
            MaxVerificationIssues = MaxVerificationIssues,
            CheckpointPath = CheckpointPath,
            CheckpointIntervalItems = CheckpointIntervalItems,
            PartialResultPolicy = PartialResultPolicy
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues, nameof(MaxVerificationIssues));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(CheckpointIntervalItems, nameof(CheckpointIntervalItems));
        if (!Enum.IsDefined(typeof(EmailStorePartialResultPolicy), PartialResultPolicy)) throw new ArgumentOutOfRangeException(nameof(PartialResultPolicy));
        if (string.IsNullOrWhiteSpace(VerificationManifestPath)) return;
        if (VerificationOptions != null && !VerificationOptions.UsesKeyedDigest)
            throw new ArgumentException("A persisted verification manifest requires keyed semantic fingerprints.", nameof(VerificationOptions));
        if (!VerifyAfterWrite)
            throw new ArgumentException("A verification manifest requires VerifyAfterWrite.", nameof(VerificationManifestPath));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStorePstConversionOptions Snapshot(EmailStorePstConversionOptions? options) {
        EmailStorePstConversionOptions copy = options?.Clone() ?? new EmailStorePstConversionOptions();
        copy.Validate();
        if (string.IsNullOrWhiteSpace(copy.DisplayName)) copy.DisplayName = null;
        if (string.IsNullOrWhiteSpace(copy.VerificationManifestPath)) copy.VerificationManifestPath = null;
        copy.CheckpointPath = string.IsNullOrWhiteSpace(copy.CheckpointPath) ? null : Path.GetFullPath(copy.CheckpointPath!);
        return copy;
    }

    internal string GetMigrationFingerprint(string destinationPath) {
        EmailSemanticComparisonOptions? verification = VerificationOptions;
        string digestKeyFingerprint = string.Empty;
        byte[]? digestKey = verification?.CopyDigestKey();
        if (digestKey != null) {
            try {
                using (System.Security.Cryptography.SHA256 sha =
                    System.Security.Cryptography.SHA256.Create()) {
                    digestKeyFingerprint = EmailHashing.ToHexLower(sha.ComputeHash(digestKey));
                }
            }
            finally { Array.Clear(digestKey, 0, digestKey.Length); }
        }
        string value = string.Join("|", "OfficeIMO.StoreMigration.Options.v2",
            Path.GetFullPath(destinationPath), FileConflict == OfficeFileConflictPolicy.Replace, LossPolicy == OfficeLossPolicy.Fail,
            ContinueOnError, IncludeAssociatedItems, IncludeOrphanedItems,
            IncludeSearchFolders, MaxItems, MaxNestedMessageDepth, DisplayName ?? string.Empty,
            VerifyAfterWrite, VerificationManifestPath == null ? string.Empty :
                Path.GetFullPath(VerificationManifestPath), MaxVerificationIssues,
            verification?.Profile.ToString() ?? string.Empty,
            verification?.IncludeAttachmentContent.ToString() ?? string.Empty,
            verification?.MaxAttachmentBytes.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxTotalAttachmentBytes.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxEmbeddedMessageDepth.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxDifferences.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            digestKeyFingerprint,
            MaxOutputBytes);
        // Preserve existing fingerprints for the default verification policy.
        if (verification?.IncludeEmbeddedMessageContent == false) value += "|omit-embedded";
        return EmailHashing.ComputeSha256HexLower(value);
    }
}
