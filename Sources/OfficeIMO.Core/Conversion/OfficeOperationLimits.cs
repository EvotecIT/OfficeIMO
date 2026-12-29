namespace OfficeIMO;

/// <summary>Shared resource limits for one local document workflow.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeOperationLimits {
    /// <summary>Maximum primary or comparison input size.</summary>
    public long MaxInputBytes { get; set; } = 256L * 1024L * 1024L;

    /// <summary>Maximum generated artifact size.</summary>
    public long MaxOutputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>Maximum characters in each XML part read by built-in Open XML, Draw and Visio conversions, or in a complete legacy Visio XML source. Default: 256 Mi.</summary>
    public long MaxXmlCharactersInPart { get; set; } = 256L * 1024L * 1024L;

    internal OfficeOperationLimits CloneAndValidate() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxOutputBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxXmlCharactersInPart);
        return new OfficeOperationLimits {
            MaxInputBytes = MaxInputBytes,
            MaxOutputBytes = MaxOutputBytes,
            MaxXmlCharactersInPart = MaxXmlCharactersInPart
        };
    }
}
