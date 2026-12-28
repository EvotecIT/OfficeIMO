using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for converting a supported mailbox store into a new Unicode PST.</summary>
/// <remarks>
/// Like the other mailbox exports, a conversion writes every item it can. The report names the items that were skipped or changed,
/// and with <see cref="VerifyAfterWrite"/> each item that differs from its source. Under <see cref="OfficeLossPolicy.Fail"/> any of
/// these stops the conversion before the destination changes.
/// <see cref="OfficeOutputOptions.FileConflict"/> covers the PST and its verification manifest.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the PST file and has no limit by default. Progress counts inspected items
/// and never carries message content.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>
    /// Whether items that cannot be read, or that a PST cannot hold, are reported and skipped instead of stopping the conversion.
    /// Defaults to true.
    /// </summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Items written to the PST. Associated and orphaned items are left out unless requested. Every folder and its normal items are always included.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope();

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
    public int CheckpointInterval { get; set; } = 1_000;

    /// <summary>Whether a failed or canceled export keeps <see cref="CheckpointPath"/> so it can be resumed. Defaults to true.</summary>
    public bool KeepCheckpoint { get; set; } = true;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstExportOptions Clone() => (EmailStorePstExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStorePstExportOptions {
            ContinueOnError = ContinueOnError,
            Scope = Scope?.Clone()!,
            IncludeSearchFolders = IncludeSearchFolders,
            MaxItems = MaxItems,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            DisplayName = DisplayName,
            VerifyAfterWrite = VerifyAfterWrite,
            VerificationOptions = VerificationOptions?.Copy(),
            VerificationManifestPath = VerificationManifestPath,
            MaxVerificationIssues = MaxVerificationIssues,
            CheckpointPath = CheckpointPath,
            CheckpointInterval = CheckpointInterval,
            KeepCheckpoint = KeepCheckpoint
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        EmailStoreScope.Require(Scope, "PST export", folder: false, withoutRegular: false);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues, nameof(MaxVerificationIssues));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(CheckpointInterval, nameof(CheckpointInterval));
        if (string.IsNullOrWhiteSpace(VerificationManifestPath)) return;
        if (VerificationOptions != null && !VerificationOptions.UsesKeyedDigest)
            throw new ArgumentException("A persisted verification manifest requires keyed semantic fingerprints.", nameof(VerificationOptions));
        if (!VerifyAfterWrite)
            throw new ArgumentException("A verification manifest requires VerifyAfterWrite.", nameof(VerificationManifestPath));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStorePstExportOptions Snapshot(EmailStorePstExportOptions? options) {
        EmailStorePstExportOptions copy = options?.Clone() ?? new EmailStorePstExportOptions();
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
            ContinueOnError, Scope.IncludeAssociatedItems, Scope.IncludeOrphanedItems,
            IncludeSearchFolders, MaxItems, MaxNestedMessageDepth, DisplayName ?? string.Empty,
            VerifyAfterWrite, VerificationManifestPath == null ? string.Empty :
                Path.GetFullPath(VerificationManifestPath), MaxVerificationIssues,
            verification?.Profile.ToString() ?? string.Empty,
            verification?.IncludeAttachmentContent.ToString() ?? string.Empty,
            verification?.MaxAttachmentBytes.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxTotalAttachmentBytes.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxNestedMessageDepth.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            verification?.MaxDifferences.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            digestKeyFingerprint,
            MaxOutputBytes);
        // Preserve existing fingerprints for the default verification policy.
        if (verification?.IncludeEmbeddedMessageContent == false) value += "|omit-embedded";
        return EmailHashing.ComputeSha256HexLower(value);
    }
}
