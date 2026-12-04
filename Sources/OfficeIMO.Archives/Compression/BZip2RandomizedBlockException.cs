namespace OfficeIMO.Archives.Compression;

internal sealed class BZip2RandomizedBlockException(long offset)
    : NotSupportedException($"Legacy randomized bzip2 blocks are unsupported (byte {offset}).") {
    internal const string DiagnosticCode = "BZIP2_RANDOMIZED";
}
