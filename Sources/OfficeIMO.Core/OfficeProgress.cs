namespace OfficeIMO;

/// <summary>Stage reported by an export, conversion, render or save.</summary>
public enum OfficeProgressStage {
    /// <summary>An output is being produced.</summary>
    Rendering = 0,

    /// <summary>A finished output is being written to its destination.</summary>
    Saving = 1,

    /// <summary>An output was produced or written.</summary>
    Completed = 2
}

/// <summary>Progress snapshot reported through <see cref="OfficeOutputOptions.Progress"/>.</summary>
public sealed class OfficeProgress {
    /// <summary>Creates an immutable progress snapshot.</summary>
    public OfficeProgress(OfficeProgressStage stage, int completedCount, int? totalCount = null, string? name = null, string? destinationPath = null, long? completedBytes = null) {
        Stage = stage;
        CompletedCount = completedCount;
        TotalCount = totalCount;
        Name = name;
        DestinationPath = destinationPath;
        CompletedBytes = completedBytes;
    }

    /// <summary>Current stage.</summary>
    public OfficeProgressStage Stage { get; }

    /// <summary>Number of completed outputs.</summary>
    public int CompletedCount { get; }

    /// <summary>Total expected output count when known.</summary>
    public int? TotalCount { get; }

    /// <summary>Name of the current output when known.</summary>
    public string? Name { get; }

    /// <summary>Normalized destination path of the current output when saving to a file.</summary>
    public string? DestinationPath { get; }

    /// <summary>Source bytes processed so far when the operation counts them.</summary>
    public long? CompletedBytes { get; }
}
