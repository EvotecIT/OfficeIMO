using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Buffers package content in memory. Reaching the bound is reported as <see cref="ExcelSaveOptions.MaxInMemoryPackageBytes"/>, not as an oversized output.</summary>
    internal sealed class ExcelMemoryLimitStream(long maximumBytes) : OfficeBoundedMemoryStream(maximumBytes) {
        protected override Exception CreateLimitException(long limit) =>
            ExcelDocument.CreatePackageMaterializationLimitException($"The Excel package exceeds the {limit}-byte in-memory save limit.");
    }
}
