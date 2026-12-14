namespace OfficeIMO;

/// <summary>Whether HTML output is a complete document or a fragment for a host page.</summary>
public enum OfficeHtmlShell {
    /// <summary>Writes a complete HTML document with its own head and body.</summary>
    Document = 0,

    /// <summary>Writes only the content, for insertion into an existing page.</summary>
    Fragment = 1
}
