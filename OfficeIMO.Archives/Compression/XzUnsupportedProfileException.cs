namespace OfficeIMO.Archives.Compression;

internal sealed class XzUnsupportedProfileException(string message) : NotSupportedException(message) {
    internal const string DiagnosticCode = "XZ_PROFILE";
}
