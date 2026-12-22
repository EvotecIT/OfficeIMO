namespace OfficeIMO.Pdf;

/// <summary>How a serialized file stores and locates its indirect objects.</summary>
internal enum PdfFileForm {
    /// <summary>Every object on its own, located by a cross-reference table and trailer.</summary>
    ClassicTable = 0,
    /// <summary>Every object on its own, located by a cross-reference stream (PDF 1.5).</summary>
    CrossReferenceStream = 1,
    /// <summary>Objects without stream data packed into object streams, located by a cross-reference stream (PDF 1.5).</summary>
    ObjectStreams = 2
}
