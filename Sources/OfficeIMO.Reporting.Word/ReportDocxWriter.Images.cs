using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private const int NoNamespace = OfficeXmlNamespaces.None;
    private const int Drawing = OfficeXmlNamespaces.DrawingML;
    private const int WordDrawing = OfficeXmlNamespaces.WordprocessingDrawing;
    private const int Picture = OfficeXmlNamespaces.Picture;
    private readonly Dictionary<byte[], ImagePart> _images = new();
    private int _drawingCount;

    private void WritePicture(int paragraph, PlacedReportImage image, SectionLosses losses) {
        if (!_images.TryGetValue(image.Bytes, out var part)) {
            part = AddImage(image.Bytes, losses.Location);
            _images.Add(image.Bytes, part);
        }
        Charge(part.Length);
        losses.Bitmap |= part.Normalized;
        string width = DrawingSize(image.Rectangle.Width, losses.Location);
        string height = DrawingSize(image.Rectangle.Height, losses.Location);
        string id = Number(++_drawingCount);
        string name = "Picture " + id;

        int inline = Append(Append(Append(paragraph, "r"), "drawing"), "inline", WordDrawing);
        Extent(Append(inline, "extent", WordDrawing));
        int documentProperties = Append(inline, "docPr", WordDrawing);
        Identity(documentProperties);
        if (image.Hyperlink is { } target) {
            int link = Append(documentProperties, "hlinkClick", Drawing);
            Attribute(link, "id", AddExternalLink(target, image.ToolTip), OfficeXmlNamespaces.Relationships);
            if (image.ToolTip is { } hint) {
                Attribute(documentProperties, "descr", hint, NoNamespace);
                Attribute(link, "tooltip", hint, NoNamespace);
            }
        }
        int graphicData = Append(Append(inline, "graphic", Drawing), "graphicData", Drawing);
        Attribute(graphicData, "uri", _document.Namespaces.GetUri(Picture), NoNamespace);
        int picture = Append(graphicData, "pic", Picture);
        int properties = Append(picture, "nvPicPr", Picture);
        Identity(Append(properties, "cNvPr", Picture));
        Append(properties, "cNvPicPr", Picture);
        int fill = Append(picture, "blipFill", Picture);
        Attribute(Append(fill, "blip", Drawing), "embed", part.Id, OfficeXmlNamespaces.Relationships);
        Append(Append(fill, "stretch", Drawing), "fillRect", Drawing);
        int shape = Append(picture, "spPr", Picture);
        int transform = Append(shape, "xfrm", Drawing);
        int offset = Append(transform, "off", Drawing);
        Attribute(offset, "x", "0", NoNamespace);
        Attribute(offset, "y", "0", NoNamespace);
        Extent(Append(transform, "ext", Drawing));
        int geometry = Append(shape, "prstGeom", Drawing);
        Attribute(geometry, "prst", "rect", NoNamespace);
        Append(geometry, "avLst", Drawing);

        void Extent(int element) {
            Attribute(element, "cx", width, NoNamespace);
            Attribute(element, "cy", height, NoNamespace);
        }

        void Identity(int element) {
            Attribute(element, "id", id, NoNamespace);
            Attribute(element, "name", name, NoNamespace);
        }
    }

    private ImagePart AddImage(byte[] bytes, string location) {
        Charge(bytes.LongLength);
        if (!OfficeImageReader.TryIdentify(bytes, null, out var info)
            || info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Bmp)) {
            throw BrokenImage();
        }
        Charge((long)info.Width * info.Height);
        bool normalize = info.Format == OfficeImageFormat.Bmp;
        if (normalize) {
            if (!OfficeImagePngConverter.TryConvertToPng(bytes, new OfficeRasterDecodeOptions { CancellationToken = _token },
                out byte[] png, out _)) throw BrokenImage();
            bytes = png;
        } else if (!OfficeImageReader.TryValidateContent(bytes, null, _token, out _)) {
            throw BrokenImage();
        }

        bool jpeg = info.Format == OfficeImageFormat.Jpeg;
        string target = "media/image" + Number(_images.Count + 1) + (jpeg ? ".jpg" : ".png");
        _package.CreateBinaryPart("/word/" + target, jpeg ? "image/jpeg" : "image/png", bytes);
        string id = _package.AddRelationship(MainPart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", target);
        return new ImagePart(id, bytes.LongLength, normalize);

        ReportException BrokenImage() => new("REPORT_DOCX_IMAGE", location,
            "The report contains an invalid picture or a picture format without a qualified editable DOCX representation.");
    }

    private static string DrawingSize(double points, string location) {
        if (!(points > 0 && points <= OfficeLength.Emus(int.MaxValue).ToPoints())) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "The picture extent is outside Word's drawing range.");
        }
        long emus = OfficeLength.Points(points).ToEmus();
        if (emus <= 0) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "A DOCX picture requires a positive size at drawing precision.");
        }
        return Number(emus);
    }

    private readonly record struct ImagePart(string Id, long Length, bool Normalized);
}
