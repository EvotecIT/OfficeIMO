namespace OfficeIMO.Pdf;

/// <summary>How <see cref="PdfDocument.Load(System.IO.Stream, PdfLoadOptions?, System.Threading.CancellationToken)"/> and the path overload read their input.</summary>
public enum PdfInputMode {
    /// <summary>Read the whole input into a buffer the document owns. The input can be closed or reused after loading.</summary>
    Buffered = 0,

    /// <summary>
    /// Read the input in place with bounded reads and fetch objects as they are needed, for large files. The document
    /// keeps the stream or file open until it is disposed; keep a stream open and unchanged until then.
    /// </summary>
    Seekable = 1
}
