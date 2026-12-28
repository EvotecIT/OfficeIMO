using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void AppendPageImageDraw(StringBuilder sb, PageImage img) {
        if (img.ClipPath != null) {
            new ContentStreamBuilder(sb)
                .SaveState();
            AppendClipPath(sb, img.ClipPath, img.ClipX, img.ClipY, img.ClipHeight);
        }

        bool hasAlternativeText = !img.SuppressAccessibilityWrapper && !string.IsNullOrWhiteSpace(img.AlternativeText);
        if (hasAlternativeText) {
            sb.Append(img.EquationText == null ? "/Figure << /Alt " : "/Formula << /Alt ")
                .Append(PdfSyntaxEscaper.TextString(img.AlternativeText!));
            if (img.EquationText != null) sb.Append(" /ActualText ").Append(PdfSyntaxEscaper.TextString(img.EquationText));
            if (img.MarkedContentId.HasValue) {
                sb.Append(" /MCID ")
                    .Append(img.MarkedContentId.Value.ToString(CultureInfo.InvariantCulture));
            }

            sb.Append(" >> BDC\n");
        } else if (!img.SuppressAccessibilityWrapper && img.IsDecorativeArtifact) {
            sb.Append(PdfPageContentCompactor.LayoutArtifactBegin);
        }

        OfficeTransform imageTransform = img.UnitSquareTransform ?? new OfficeImageProjection(
            new OfficeImagePlacement(img.X, img.Y, img.W, img.H),
            rotationDegrees: img.RotationAngle,
            rotationCenterX: img.RotationCenterX,
            rotationCenterY: img.RotationCenterY,
            flipHorizontal: img.HorizontalFlip,
            flipVertical: img.VerticalFlip)
            .CreateUnitSquareTransform();

        if (img.IsForeground) imageTransform = imageTransform.Then(img.ForegroundTransform);
        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (!string.IsNullOrEmpty(img.GraphicsStateName)) {
            content.GraphicsState(img.GraphicsStateName!);
        }

        content
            .TransformMatrix(imageTransform);
        if (img.SourceCrop.HasCrop) {
            double clipWidth = 1D - img.SourceCrop.Left - img.SourceCrop.Right;
            double clipHeight = 1D - img.SourceCrop.Top - img.SourceCrop.Bottom;
            content.Rectangle(img.SourceCrop.Left, img.SourceCrop.Bottom, clipWidth, clipHeight)
                .ClipPath()
                .EndPath();
        }

        if (img.SvgForm != null || img.SvgContent != null) {
            // SVG paint is in drawing units; scale the drawing onto the image's unit square.
            OfficeDrawing drawing = img.SvgDrawing!;
            content.TransformMatrix(OfficeTransform.Scale(1D / drawing.Width, 1D / drawing.Height));
            if (img.SvgForm != null) {
                content.XObject(img.SvgForm.ResourceName);
            } else {
                string svgContent = img.SvgImages == null ? img.SvgContent! : ReplaceInlineImageDrawTokens(img.SvgContent!, img.SvgImages);
                sb.Append(svgContent);
                if (svgContent.Length > 0 && svgContent[svgContent.Length - 1] != '\n') sb.Append('\n');
            }
            content.RestoreState();
        } else {
            if (img.Orientation != OfficeImageOrientation.Normal) {
                content.TransformMatrix(GetImageOrientationTransform(img.Orientation));
            }
            content.XObject(img.Name)
                .RestoreState();
        }

        if (img.Outline != null) AppendPageImageOutline(sb, img, img.Outline);
        sb.Append(img.SearchableTextContent);
        if (hasAlternativeText || !img.SuppressAccessibilityWrapper && img.IsDecorativeArtifact) {
            sb.Append("EMC\n");
        }

        if (img.ClipPath != null) {
            new ContentStreamBuilder(sb)
                .RestoreState();
        }
    }

    /// <summary>The part of a page the picture shows, before it is turned: a crop leaves out what it cuts off.</summary>
    private static (double Left, double Bottom, double Right, double Top) GetShownImageArea(PageImage image) {
        OfficeImageSourceCrop crop = image.SourceCrop;
        double left = image.X + image.W * crop.Left, right = image.X + image.W * (1D - crop.Right);
        double bottom = image.Y + image.H * crop.Bottom, top = image.Y + image.H * (1D - crop.Top);
        (double centerX, double centerY) = GetImageRotationCenter(image);
        if (image.HorizontalFlip) (left, right) = (2D * centerX - right, 2D * centerX - left);
        if (image.VerticalFlip) (bottom, top) = (2D * centerY - top, 2D * centerY - bottom);
        return (left, bottom, right, top);
    }

    /// <summary>The point a picture is turned and flipped around.</summary>
    private static (double X, double Y) GetImageRotationCenter(PageImage image) =>
        (image.RotationCenterX ?? image.X + image.W / 2D, image.RotationCenterY ?? image.Y + image.H / 2D);

    private static void AppendPageImageOutline(StringBuilder sb, PageImage image, PdfImageOutline outline) {
        (double left, double bottom, double right, double top) = GetShownImageArea(image);
        (double centerX, double centerY) = GetImageRotationCenter(image);
        double half = outline.Width / 2D;
        OfficeTransform transform = image.RotationAngle == 0D ? OfficeTransform.Identity
            : OfficeTransform.RotateDegrees(image.RotationAngle, centerX, centerY);
        if (image.IsForeground) transform = transform.Then(image.ForegroundTransform);
        ContentStreamBuilder content = new ContentStreamBuilder(sb).SaveState();
        if (!string.IsNullOrEmpty(image.GraphicsStateName)) content.GraphicsState(image.GraphicsStateName!);
        if (transform != OfficeTransform.Identity) content.TransformMatrix(transform);
        content.StrokeColor(outline.Color).LineWidth(outline.Width).LineJoin(outline.Mitered ? 0 : 1);
        if (outline.DashStyle != OfficeStrokeDashStyle.Solid) ApplyStrokeDashStyle(content, outline.DashStyle, outline.Width, hasExplicitLineCap: false);
        content.Rectangle(left - half, bottom - half, right - left + outline.Width, top - bottom + outline.Width)
            .StrokePath()
            .RestoreState();
    }

}
