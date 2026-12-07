using System.IO.Compression;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word;

public sealed partial class WordDocumentWriter {
    private const string Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static readonly byte[] PngSignature = [137, 80, 78, 71, 13, 10, 26, 10];
    private static readonly byte[] JpegSignature = [255, 216, 255];
    private readonly Dictionary<string, DeclaredImage> _images = new(StringComparer.Ordinal);
    private uint _drawingId;

    private sealed class DeclaredImage {
        internal DeclaredImage(int ordinal, OfficeImageFormat format, Func<Stream> openSource) {
            bool isPng = format == OfficeImageFormat.Png;
            Part = "media/image" + Number(ordinal) + (isPng ? ".png" : ".jpg");
            RelationshipId = "rIdImage" + Number(ordinal);
            ContentType = isPng ? "image/png" : "image/jpeg";
            Signature = isPng ? PngSignature : JpegSignature;
            OpenSource = openSource;
        }

        internal string Part { get; }
        internal string RelationshipId { get; }
        internal string ContentType { get; }
        internal byte[] Signature { get; }
        internal Func<Stream> OpenSource { get; }
        internal bool Used { get; set; }
    }

    /// <summary>Declares a PNG or JPEG asset for reuse in subsequent image paragraphs.</summary>
    /// <param name="id">A unique caller-supplied image identifier.</param>
    /// <param name="format">PNG or JPEG.</param>
    /// <param name="openSource">Returns an owned readable stream positioned at the image. Called at completion only for used images.</param>
    /// <param name="cancellationToken">Cancels the declaration.</param>
    public void DefineImage(string id, OfficeImageFormat format, Func<Stream> openSource, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        ArgumentNullException.ThrowIfNull(openSource);
        if (format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg))
            throw new ArgumentOutOfRangeException(nameof(format), "The streamed writer supports PNG and JPEG.");
        EnterWrite(cancellationToken);
        try {
            ReserveResource();
            if (_images.ContainsKey(id)) throw new ArgumentException("This image identifier is already declared.", nameof(id));
            _images.Add(id, new DeclaredImage(_images.Count + 1, format, openSource));
        } finally {
            ExitWrite();
        }
    }

    /// <summary>Writes an inline image in a new paragraph using a previously declared asset.</summary>
    public void WriteImage(string id, OfficeLength width, OfficeLength height, string? alternativeText = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        long horizontal = width.ToEmus();
        long vertical = height.ToEmus();
        const int maxDrawingEmus = 2147483647;
        if (horizontal is <= 0 or > maxDrawingEmus) throw new ArgumentOutOfRangeException(nameof(width));
        if (vertical is <= 0 or > maxDrawingEmus) throw new ArgumentOutOfRangeException(nameof(height));
        WriteContent(cancellationToken, xml => {
            if (!_images.TryGetValue(id, out var image)) throw new ArgumentException("Declare the image before using it.", nameof(id));
            image.Used = true;
            WriteInlineImage(xml, image, Number(checked(++_drawingId)), Number(horizontal), Number(vertical), alternativeText);
        });
    }

    private static void WriteInlineImage(XmlWriter xml, DeclaredImage image, string instanceId, string width, string height,
        string? alt) {
        Start(xml, "p");
        Start(xml, "r");
        Start(xml, "drawing");
        xml.WriteStartElement("wp", "inline", Wp);
        xml.WriteStartElement("wp", "extent", Wp);
        WriteExtent(xml, width, height);
        xml.WriteStartElement("wp", "docPr", Wp);
        xml.WriteAttributeString("id", instanceId);
        xml.WriteAttributeString("name", "Image " + instanceId);
        if (alt != null) xml.WriteAttributeString("descr", alt);
        xml.WriteEndElement();

        xml.WriteStartElement("a", "graphic", A);
        xml.WriteStartElement("a", "graphicData", A);
        xml.WriteAttributeString("uri", Pic);
        xml.WriteStartElement("pic", "pic", Pic);
        xml.WriteStartElement("pic", "nvPicPr", Pic);
        xml.WriteStartElement("pic", "cNvPr", Pic);
        xml.WriteAttributeString("id", "0");
        xml.WriteAttributeString("name", Path.GetFileName(image.Part));
        xml.WriteEndElement();
        xml.WriteStartElement("pic", "cNvPicPr", Pic);
        xml.WriteEndElement();
        xml.WriteEndElement();

        xml.WriteStartElement("pic", "blipFill", Pic);
        xml.WriteStartElement("a", "blip", A);
        xml.WriteAttributeString("r", "embed", R, image.RelationshipId);
        xml.WriteEndElement();
        xml.WriteStartElement("a", "stretch", A);
        xml.WriteStartElement("a", "fillRect", A);
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteEndElement();

        xml.WriteStartElement("pic", "spPr", Pic);
        xml.WriteStartElement("a", "xfrm", A);
        xml.WriteStartElement("a", "off", A);
        xml.WriteAttributeString("x", "0");
        xml.WriteAttributeString("y", "0");
        xml.WriteEndElement();
        xml.WriteStartElement("a", "ext", A);
        WriteExtent(xml, width, height);
        xml.WriteEndElement();
        xml.WriteStartElement("a", "prstGeom", A);
        xml.WriteAttributeString("prst", "rect");
        xml.WriteStartElement("a", "avLst", A);
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteEndElement();
        xml.WriteEndElement(); // pic
        xml.WriteEndElement(); // graphicData
        xml.WriteEndElement(); // graphic
        xml.WriteEndElement(); // inline
        xml.WriteEndElement(); // drawing
        xml.WriteEndElement(); // r
        xml.WriteEndElement(); // p
    }

    private static void WriteExtent(XmlWriter xml, string width, string height) {
        xml.WriteAttributeString("cx", width);
        xml.WriteAttributeString("cy", height);
        xml.WriteEndElement();
    }

    private static void WriteImageResource(OfficeOpcStreamingArchive archive, DeclaredImage image, byte[] buffer, CancellationToken token) {
        using Stream source = image.OpenSource() ?? throw new InvalidOperationException("The image factory returned no stream.");
        if (!source.CanRead) throw new InvalidOperationException("The image factory returned a stream that cannot be read.");
        foreach (byte value in image.Signature) {
            token.ThrowIfCancellationRequested();
            if (source.ReadByte() != value) throw new InvalidDataException("The image does not match its declared format.");
        }

        using Stream destination = archive.OpenEntry("word/" + image.Part, CompressionLevel.NoCompression);
        destination.Write(image.Signature, 0, image.Signature.Length);
        while (true) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(buffer, 0, buffer.Length);
            if (count == 0) break;
            destination.Write(buffer, 0, count);
        }
    }
}
