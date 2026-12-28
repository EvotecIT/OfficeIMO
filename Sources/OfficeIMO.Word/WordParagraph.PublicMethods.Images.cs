#pragma warning disable RS0026 // Each AddImage overload takes a different required image source, so calls stay unambiguous.
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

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

    /// <summary>Embeds an image stream without disposing the caller's stream. The format is read from the content unless <see cref="WordImageOptions.FileName"/> names it.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null,
        WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        var resolved = options ?? new WordImageOptions();
        string fileName = ResolveImageFileName(stream, resolved.FileName);
        if (resolved.Vml) return resolved.Apply(InsertImageVml(stream, fileName, width?.ToPoints(), height?.ToPoints(), resolved.AltText));
        return AttachImage(new WordImage(_document, this, stream, fileName, width?.ToPixels(), height?.ToPixels(), resolved.Wrapping, resolved.AltText), resolved);
    }

    /// <summary>Embeds image bytes. The format is read from the content unless <see cref="WordImageOptions.FileName"/> names it.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordImage AddImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null,
        WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(imageBytes);
        using var stream = new MemoryStream(imageBytes, writable: false);
        return AddImage(stream, width, height, options);
    }

    /// <summary>Adds an image that stays a link to an external address instead of being embedded.</summary>
    /// <param name="uri">Image address.</param>
    /// <param name="width">Displayed width.</param>
    /// <param name="height">Displayed height.</param>
    /// <param name="options">Placement and metadata options. VML is not supported for linked images.</param>
    public WordImage AddLinkedImage(Uri uri, OfficeLength width, OfficeLength height, WordImageOptions? options = null) {
        ArgumentNullException.ThrowIfNull(uri);
        var resolved = options ?? new WordImageOptions();
        if (resolved.Vml) throw new ArgumentException("VML images must be embedded from a file, stream or bytes.", nameof(options));
        return AttachImage(new WordImage(_document, this, uri, width.ToPixels(), height.ToPixels(), resolved.Wrapping, resolved.AltText), resolved);
    }

    internal static string ResolveImageFileName(Stream stream, string? fileName) {
        if (!string.IsNullOrWhiteSpace(fileName)) return fileName!;
        if (stream.CanSeek) {
            long position = stream.Position;
            try {
                if (OfficeImageReader.TryIdentifyByContent(stream, null, out OfficeImageInfo info))
                    return "image" + OfficeImageInfo.GetDefaultExtension(info.Format);
            } finally {
                stream.Position = position;
            }
        }
        return "image.png";
    }

    private WordImage AttachImage(WordImage image, WordImageOptions options) {
        image.AppendDrawingTo(this);
        return options.Apply(image);
    }

    internal OfficeXmlNode AppendInlineDrawing(OfficeXmlNode content) {
        if (_wrapsParagraph && !InlineRunNode.IsNone && !IsAtParagraphEnd(InlineRunNode)) _ownedRunNode = NoNode;
        EnsureInlineRun();
        OfficeXmlNode run = InlineRunNode;
        MarkInlineEdit(run);
        return InsertBeforeTerminalExtension(run, content);
    }

    // A drawing added to the paragraph gets a run of its own at the end, after the pictures, text and links added before it.
    // A paragraph that was given its text through this run keeps the drawing beside that text.
    private static bool IsAtParagraphEnd(OfficeXmlNode run) {
        bool hasContent = false;
        foreach (OfficeXmlNode child in run.Elements()) {
            bool isText = child.Is(W, "t");
            if (isText && child.InnerText.Length > 0) return true;
            hasContent |= !isText && !child.Is(W, "rPr");
        }
        OfficeXmlNode next = run.NextSibling;
        return !hasContent && (next.IsNone || next.LocalName == "extLst");
    }

    internal WordParagraph AddTrustedExternalImage(Uri uri, double width, double height,
        WordTextWrapping wrapping = WordTextWrapping.InLineWithText, string description = "") {
        ArgumentNullException.ThrowIfNull(uri);
        if (!uri.IsFile) throw new ArgumentException("Trusted local external images must use the file scheme.", nameof(uri));
        var image = new WordImage(_document, this, uri, width, height, wrapping, description, shape: null, compressionQuality: null, allowFileUri: true);
        image.AppendDrawingTo(this);
        return this;
    }
}
