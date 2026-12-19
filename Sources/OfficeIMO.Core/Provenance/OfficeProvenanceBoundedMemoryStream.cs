using OfficeIMO.Core.Internal;

namespace OfficeIMO.Provenance;

/// <summary>Uses the shared serialization bound with provenance-specific failure classification. An asset limit bounds one part of a package, not the whole output.</summary>
internal sealed class OfficeProvenanceBoundedMemoryStream(long maximumBytes, int capacityHint = 0, bool forAsset = false)
    : OfficeBoundedMemoryStream(maximumBytes, capacityHint) {
    protected override Exception CreateLimitException(long maximumBytes) =>
        forAsset
            ? OfficeProvenanceLimitException.Create("MaxAssetBytes", null, $"The rewritten asset exceeds the configured asset limit of {maximumBytes} bytes.")
            : OfficeOutputLimit.Create($"The rewritten asset exceeds the configured output limit of {maximumBytes} bytes.", maximumBytes);
}
