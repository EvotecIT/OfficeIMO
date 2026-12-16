using OfficeIMO.Legacy;

namespace OfficeIMO.Visio.Legacy {
    /// <summary>The budgets of one bounded, read-only reconstruction of a legacy binary Visio file.</summary>
    internal sealed class VsdImportOptions {
        /// <summary>Source bytes, compound streams, records, projected items and text budgets.</summary>
        internal LegacyImportLimits Limits { get; set; } = new();

        /// <summary>Maximum cumulative bytes decoded from distinct native streams. Default: 128 MiB.</summary>
        internal int MaxDecompressedBytes { get; set; } = 128 * 1024 * 1024;

        /// <summary>Maximum pointer and reconstructed shape nesting depth. Default: 64.</summary>
        internal int MaxDepth { get; set; } = 64;

        /// <summary>The validated budgets the load options name, with the buffered input bounded by the package limit too.</summary>
        internal static VsdImportOptions From(VisioLoadOptions loadOptions) {
            ArgumentNullException.ThrowIfNull(loadOptions);
            VisioLoadLimits limits = loadOptions.Limits ?? throw new ArgumentNullException(nameof(VisioLoadOptions.Limits));
            var options = new VsdImportOptions {
                Limits = (limits.LegacyBinary ?? throw new ArgumentNullException(nameof(VisioLoadLimits.LegacyBinary))).Clone(),
                MaxDecompressedBytes = limits.MaxLegacyBinaryDecompressedBytes,
                MaxDepth = limits.MaxLegacyBinaryDepth
            };
            if (loadOptions.MaxInputBytes < options.Limits.MaxInputBytes) options.Limits.MaxInputBytes = (int)Math.Max(1, loadOptions.MaxInputBytes);
            return options.Snapshot();
        }

        internal VsdImportOptions Snapshot() {
            ArgumentNullException.ThrowIfNull(Limits);
            Limits.Validate();
            if (MaxDecompressedBytes < 1) throw new ArgumentOutOfRangeException(nameof(VisioLoadLimits.MaxLegacyBinaryDecompressedBytes));
            if (MaxDepth is < 1 or > 100) throw new ArgumentOutOfRangeException(nameof(VisioLoadLimits.MaxLegacyBinaryDepth), "Depth must be between 1 and 100.");
            return new VsdImportOptions {
                Limits = Limits.Clone(), MaxDecompressedBytes = MaxDecompressedBytes, MaxDepth = MaxDepth
            };
        }
    }
}
