using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Controls a verified atomic rewrite used to mutate an existing Unicode PST.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstMutationOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstMutationOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    private string? _backupPath;
    private Encoding _pstPasswordEncoding = Encoding.ASCII;

    /// <summary>Maximum source and resulting folders accepted by the transaction.</summary>
    public int MaxFolders { get; set; } = 100_000;

    /// <summary>Maximum source and resulting items accepted by the transaction.</summary>
    public int MaxItems { get; set; } = 1_000_000;

    /// <summary>Maximum embedded-message nesting depth read, written, and compared.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;

    /// <summary>Whether every resulting item is reopened and semantically compared before replacement.</summary>
    public bool VerifyAfterWrite { get; set; } = true;

    /// <summary>Optional semantic comparison policy used by post-write verification.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }

    /// <summary>Maximum mismatch and failure details retained in memory.</summary>
    public int MaxVerificationIssues { get; set; } = 1_000;

    /// <summary>Optional path that receives a byte-for-byte backup before the original is replaced.</summary>
    public string? BackupPath { get => _backupPath; set => _backupPath = string.IsNullOrWhiteSpace(value) ? null : Path.GetFullPath(value); }

    /// <summary>What happens when <see cref="BackupPath"/> already exists. The default is <see cref="OfficeFileConflictPolicy.Fail"/>.</summary>
    public OfficeFileConflictPolicy BackupFileConflict { get; set; } = OfficeFileConflictPolicy.Fail;

    /// <summary>Legacy PST password used to validate the source, when required.</summary>
    public string? PstPassword { get; set; }

    /// <summary>Encoding used for legacy PST password validation.</summary>
    public Encoding PstPasswordEncoding { get => _pstPasswordEncoding; set => _pstPasswordEncoding = value ?? Encoding.ASCII; }

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstMutationOptions Clone() => (EmailStorePstMutationOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStorePstMutationOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.VerificationOptions = VerificationOptions?.Copy();
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        if (FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException("A PST mutation rewrites the file it opened, so FileConflict must stay Replace.", nameof(FileConflict));
        OfficeFileCommit.ForSave(BackupFileConflict, nameof(BackupFileConflict));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFolders, nameof(MaxFolders));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues, nameof(MaxVerificationIssues));
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStorePstMutationOptions Snapshot(EmailStorePstMutationOptions? options) {
        EmailStorePstMutationOptions copy = options?.Clone() ?? new EmailStorePstMutationOptions();
        copy.Validate();
        return copy;
    }
}
