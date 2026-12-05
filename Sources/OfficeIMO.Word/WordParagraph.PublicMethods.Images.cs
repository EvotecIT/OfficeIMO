using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Embeds an image file and returns its editable occurrence.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null,
        WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(path);
        var resolved = options ?? new WordImageOptions();
        if (resolved.Vml) {
            using var stream = File.OpenRead(path);
            return resolved.Apply(InsertImageVml(stream, Path.GetFileName(path), width?.ToPoints(), height?.ToPoints(), resolved.AltText));
        }
        return AttachImage(new WordImage(_document, this, path, width?.ToPixels(), height?.ToPixels(), resolved.Wrapping, resolved.AltText), resolved);
    }

    /// <summary>Embeds an image stream without disposing the caller's stream.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(Stream stream, string fileName, OfficeLength? width = null, OfficeLength? height = null,
        WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        var resolved = options ?? new WordImageOptions();
        if (resolved.Vml) return resolved.Apply(InsertImageVml(stream, fileName, width?.ToPoints(), height?.ToPoints(), resolved.AltText));
        return AttachImage(new WordImage(_document, this, stream, fileName, width?.ToPixels(), height?.ToPixels(), resolved.Wrapping, resolved.AltText), resolved);
    }

    /// <summary>Adds a linked external image. The image remains an external relationship.</summary>
    public WordImage AddImage(Uri uri, OfficeLength width, OfficeLength height, WordImageOptions? options = null) {
        var resolved = options ?? new WordImageOptions();
        if (resolved.Vml) throw new ArgumentException("VML images must be embedded from a file or stream.", nameof(options));
        return AttachImage(new WordImage(_document, this, uri, width.ToPixels(), height.ToPixels(), resolved.Wrapping, resolved.AltText), resolved);
    }

    private WordImage AttachImage(WordImage image, WordImageOptions options) {
        image.AppendDrawingTo(this);
        return options.Apply(image);
    }

    internal OfficeXmlNode AppendInlineDrawing(OfficeXmlNode content) {
        EnsureInlineRun();
        OfficeXmlNode run = InlineRunNode;
        MarkInlineEdit(run);
        return InsertBeforeTerminalExtension(run, content);
    }

    internal WordParagraph AddTrustedExternalImage(Uri uri, double width, double height,
        WordImageTextWrapping wrapping = WordImageTextWrapping.InLineWithText, string description = "") {
        ArgumentNullException.ThrowIfNull(uri);
        if (!uri.IsFile) throw new ArgumentException("Trusted local external images must use the file scheme.", nameof(uri));
        var image = new WordImage(_document, this, uri, width, height, wrapping, description, shape: null, compressionQuality: null, allowFileUri: true);
        image.AppendDrawingTo(this);
        return this;
    }
}
