namespace OfficeIMO.Pdf;

/// <summary>Where a text search looks, and where a match was found.</summary>
[Flags]
public enum PdfTextSearchSources {
    /// <summary>Text painted on the pages.</summary>
    PageText = 1,
    /// <summary>The contents of notes, text boxes and other annotations, including hidden ones, and the page text a highlight, underline or strikeout covers when its contents do not match.</summary>
    AnnotationText = 2,
    /// <summary>The values of text and choice fields, including hidden ones.</summary>
    FormFieldValues = 4
}
