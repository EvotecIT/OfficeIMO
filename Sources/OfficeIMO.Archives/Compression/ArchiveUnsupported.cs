namespace OfficeIMO.Archives.Compression;

/// <summary>Creates the plain <see cref="NotSupportedException"/> callers see for a codec feature that is not decoded, with
/// the diagnostic code that <see cref="ArchiveReader.Verify"/> reports for it.</summary>
internal static class ArchiveUnsupported {
    internal const string RandomizedBZip2 = "BZIP2_RANDOMIZED";
    internal const string XzProfile = "XZ_PROFILE";
    private const string CodeKey = "OfficeIMO.Archives.DiagnosticCode";

    internal static NotSupportedException Create(string code, string message) => new(message) { Data = { [CodeKey] = code } };

    /// <summary>The code of an exception from <see cref="Create"/>, or null for any other.</summary>
    internal static string? Code(Exception error) => error.Data[CodeKey] as string;
}
