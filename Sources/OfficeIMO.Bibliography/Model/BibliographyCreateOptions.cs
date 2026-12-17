namespace OfficeIMO.Bibliography;

/// <summary>The destination format for <see cref="BibliographyDocument.Create(BibliographyCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class BibliographyCreateOptions {
    /// <summary>The format the bibliography is written in. Defaults to <see cref="BibliographyFormat.BibTex"/>.</summary>
    public BibliographyFormat Format { get; set; } = BibliographyFormat.BibTex;
}
