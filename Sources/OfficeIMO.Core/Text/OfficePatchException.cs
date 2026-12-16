using System.Globalization;

namespace OfficeIMO;

/// <summary>
/// Raised when a JSON Patch or JSON Merge Patch cannot be applied to a structured document such as YAML or TOML: the
/// patch is malformed, a <c>test</c> fails, a pointer addresses nothing, or the document refuses an edit. The document
/// is unchanged when it is raised.
/// </summary>
public sealed class OfficePatchException : InvalidOperationException {
    internal OfficePatchException(int operationIndex, string? path, string message, Exception? innerException)
        : base(operationIndex < 0 ? message : "Patch operation " + operationIndex.ToString(CultureInfo.InvariantCulture) + (path is null ? string.Empty : " at '" + path + "'") + " failed: " + message, innerException) {
        OperationIndex = operationIndex;
        Path = path;
    }

    /// <summary>Gets the zero-based index of the JSON Patch operation that failed, or -1 when the patch as a whole did.</summary>
    public int OperationIndex { get; }

    /// <summary>Gets the <c>path</c> member of the operation that failed, when it has one.</summary>
    public string? Path { get; }
}
