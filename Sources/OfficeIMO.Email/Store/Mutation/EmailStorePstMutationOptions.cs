using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Controls a verified atomic rewrite used to mutate an existing Unicode PST.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstMutationOptions {
    private string? _backupPath;
    private Encoding _pstPasswordEncoding = Encoding.ASCII;

    /// <summary>Maximum source and resulting folders accepted by the transaction.</summary>
    public int MaxFolderCount { get; set; } = 100_000;

    /// <summary>Maximum source and resulting items accepted by the transaction.</summary>
    public int MaxItemCount { get; set; } = 1_000_000;

    /// <summary>Maximum embedded-message nesting depth read, written, and compared.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;

    /// <summary>What a fidelity warning or error does. <see cref="OfficeLossPolicy.Fail"/>, the default, leaves the destination untouched.</summary>
    public OfficeLossPolicy LossPolicy { get; set; } = OfficeLossPolicy.Fail;

    /// <summary>Whether every resulting item is reopened and semantically compared before replacement.</summary>
    public bool VerifyAfterWrite { get; set; } = true;

    /// <summary>Optional semantic comparison policy used by post-write verification.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }

    /// <summary>Maximum mismatch and failure details retained in memory.</summary>
    public int MaxVerificationIssues { get; set; } = 1_000;

    /// <summary>Optional path that receives a byte-for-byte backup before the original is replaced.</summary>
    public string? BackupPath { get => _backupPath; set => _backupPath = string.IsNullOrWhiteSpace(value) ? null : Path.GetFullPath(value); }

    /// <summary>Whether an existing backup path may be atomically replaced.</summary>
    public bool OverwriteBackup { get; set; }

    /// <summary>Legacy PST password used to validate the source, when required.</summary>
    public string? PstPassword { get; set; }

    /// <summary>Encoding used for legacy PST password validation.</summary>
    public Encoding PstPasswordEncoding { get => _pstPasswordEncoding; set => _pstPasswordEncoding = value ?? Encoding.ASCII; }

    internal EmailStorePstMutationOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFolderCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItemCount);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues);
        return this;
    }

}
