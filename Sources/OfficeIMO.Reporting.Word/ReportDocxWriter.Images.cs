using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Word;

namespace OfficeIMO.Reporting.Word;

internal sealed partial class ReportDocxWriter {
    private readonly Dictionary<byte[], Picture> _pictures = new();

    private void WritePicture(WordParagraph paragraph, PlacedReportImage image, SectionLosses losses) {
        if (!_pictures.TryGetValue(image.Bytes, out var picture)) {
            picture = PreparePicture(image.Bytes, losses.Location);
            _pictures.Add(image.Bytes, picture);
        }
        Charge(picture.Bytes.LongLength);
        losses.Bitmap |= picture.Normalized;
        var options = new WordImageOptions { FileName = picture.FileName };
        if (image.ToolTip is { } hint) {
            VerifyText(hint, losses.Location);
            options.AltText = hint;
        }
        if (image.Hyperlink is { } target) {
            Charge(target.Length);
            VerifyText(target, losses.Location);
            options.Hyperlink = new Uri(target, UriKind.Absolute);
        }
        using var stream = new MemoryStream(picture.Bytes, writable: false);
        var added = paragraph.AddImage(stream, picture.FileName, DrawingSize(image.Rectangle.Width, losses.Location),
            DrawingSize(image.Rectangle.Height, losses.Location), options);
        if (options.Hyperlink is not null && image.ToolTip is { } tip) added.HyperlinkTooltip = tip;
    }

    private Picture PreparePicture(byte[] bytes, string location) {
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
        return new Picture(bytes, info.Format == OfficeImageFormat.Jpeg ? "picture.jpg" : "picture.png", normalize);

        ReportException BrokenImage() => new("REPORT_DOCX_IMAGE", location,
            "The report contains an invalid picture or a picture format without a qualified editable DOCX representation.");
    }

    private static OfficeLength DrawingSize(double points, string location) {
        if (!(points > 0 && points <= OfficeLength.Emus(int.MaxValue).ToPoints())) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "The picture extent is outside Word's drawing range.");
        }
        var size = OfficeLength.Points(points);
        if (size.ToEmus() <= 0) {
            throw new ReportException("REPORT_DOCX_GEOMETRY", location, "A DOCX picture requires a positive size at drawing precision.");
        }
        return size;
    }

    private readonly record struct Picture(byte[] Bytes, string FileName, bool Normalized);
}
