using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for creating a Unicode PST file.</summary>
/// <remarks>
/// Under <see cref="OfficeLossPolicy.Fail"/> a fidelity warning prevents completion and leaves an existing destination untouched.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the completed PST file and has no limit by default. An item or folder that
/// would take <see cref="EmailStorePstWriter.ProjectedLength"/> past it is refused without changing the file, so a caller can complete
/// the PST and continue in a new one. Progress counts items and the projected file size and never carries message content.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstWriterOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstWriterOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Display name stored in the message-store object. Null writes "OfficeIMO Personal Folders".</summary>
    public string? DisplayName { get; set; }

    /// <summary>Maximum folders accepted by one writer. Defaults to 100,000.</summary>
    public int MaxFolders { get; set; } = 100_000;

    /// <summary>Maximum top-level items accepted by one writer. There is no limit by default.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Maximum embedded-message nesting depth written. Defaults to 32.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;

    /// <summary>Optional durable state file used to resume an <see cref="EmailStorePstWriter"/>.</summary>
    public string? CheckpointPath { get; set; }

    /// <summary>Newly accepted items between automatic durable checkpoints. Defaults to 1,000.</summary>
    public int CheckpointIntervalItems { get; set; } = 1_000;

    /// <summary>Maximum fixed index records sorted in managed memory at one time. Defaults to 65,536.</summary>
    public int MaxIndexRecordsInMemory { get; set; } = 65_536;

    /// <summary>Whether an incomplete writer preserves or creates its checkpoint when disposed. Defaults to true.</summary>
    public bool RetainCheckpointOnDispose { get; set; } = true;

    /// <summary>Maximum detailed diagnostics retained in managed memory and checkpoints. Defaults to 10,000.</summary>
    public int MaxDiagnostics { get; set; } = 10_000;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstWriterOptions Clone() => (EmailStorePstWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStorePstWriterOptions {
            DisplayName = DisplayName,
            MaxFolders = MaxFolders,
            MaxItems = MaxItems,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            CheckpointPath = CheckpointPath,
            CheckpointIntervalItems = CheckpointIntervalItems,
            MaxIndexRecordsInMemory = MaxIndexRecordsInMemory,
            RetainCheckpointOnDispose = RetainCheckpointOnDispose,
            MaxDiagnostics = MaxDiagnostics
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFolders, nameof(MaxFolders));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(CheckpointIntervalItems, nameof(CheckpointIntervalItems));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxIndexRecordsInMemory, nameof(MaxIndexRecordsInMemory));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnostics, nameof(MaxDiagnostics));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStorePstWriterOptions Snapshot(EmailStorePstWriterOptions? options) {
        EmailStorePstWriterOptions copy = options?.Clone() ?? new EmailStorePstWriterOptions();
        copy.Validate();
        if (string.IsNullOrWhiteSpace(copy.DisplayName)) copy.DisplayName = "OfficeIMO Personal Folders";
        copy.CheckpointPath = string.IsNullOrWhiteSpace(copy.CheckpointPath) ? null : Path.GetFullPath(copy.CheckpointPath!);
        return copy;
    }
}
