namespace OfficeIMO.OneNote;

/// <summary>How a OneNote page projects to a document or a fixed canvas.</summary>
public enum OneNoteProjectionMode {
    /// <summary>Preserve the reading order of headings, paragraphs, lists, tables, links and images.</summary>
    SemanticDocument = 0,
    /// <summary>Keep the original page layout, including positioned text, pictures and ink.</summary>
    VisualPages = 1
}
