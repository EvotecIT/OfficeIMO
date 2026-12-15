#pragma warning disable RS0026 // Each AddImage overload takes a different required image source, so calls stay unambiguous.
namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Adds an image file in a new paragraph and returns its editable occurrence.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        return AddParagraph().AddImage(path, width, height, options);
    }

    /// <summary>Adds an image stream in a new paragraph without disposing the caller's stream.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        return AddParagraph().AddImage(stream, width, height, options);
    }

    /// <summary>Adds image bytes in a new paragraph.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(imageBytes);
        return AddParagraph().AddImage(imageBytes, width, height, options);
    }
}
