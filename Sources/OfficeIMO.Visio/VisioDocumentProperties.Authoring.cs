namespace OfficeIMO.Visio;
[PowerForge.Fluent.Fluent]
public partial class VisioDocumentProperties {
    /// <summary>Sets the document title.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal VisioDocumentProperties SetTitle(string title) { Title = title; return this; }
    /// <summary>Sets the document author.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal VisioDocumentProperties SetAuthor(string author) { Author = author; return this; }
}
