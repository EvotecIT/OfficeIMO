namespace OfficeIMO;

/// <summary>
/// A loaded or created OfficeIMO document of any format. Cross-format helpers such as <c>OfficeDocument.Inspect</c> take this
/// type, so passing something that is not a document fails at compile time.
/// </summary>
public interface IOfficeDocument : IDisposable {
    /// <summary>The format of the document.</summary>
    OfficeDocumentFormat Format { get; }
}
