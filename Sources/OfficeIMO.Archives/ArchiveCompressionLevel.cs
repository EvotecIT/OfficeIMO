namespace OfficeIMO.Archives;

/// <summary>Encoder effort for the selected archive compression method.</summary>
/// <remarks>Each level produces reproducible compressed bytes for the same ordered input, metadata and options.
/// Encryption may add random salt. Higher levels may spend more time and memory searching for a smaller representation.</remarks>
public enum ArchiveCompressionLevel {
    /// <summary>Balances compression speed and output size.</summary>
    Default = 0,
    /// <summary>Uses the smallest search budget.</summary>
    Fastest,
    /// <summary>Favors encoding speed.</summary>
    Fast,
    /// <summary>Uses more search and analysis to reduce output size.</summary>
    Best,
    /// <summary>Uses the largest search budget to favor smaller output.</summary>
    Smallest
}

internal static class ArchiveCompressionLevels {
    internal static ArchiveCompressionLevel Validate(ArchiveCompressionLevel value) => value switch {
        ArchiveCompressionLevel.Default or ArchiveCompressionLevel.Fastest or ArchiveCompressionLevel.Fast
            or ArchiveCompressionLevel.Best or ArchiveCompressionLevel.Smallest => value,
        _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Unknown archive compression level.")
    };
}
