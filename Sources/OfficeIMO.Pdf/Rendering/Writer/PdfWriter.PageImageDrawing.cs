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

        sb.Append(img.SearchableTextContent);
        if (hasAlternativeText || !img.SuppressAccessibilityWrapper && img.IsDecorativeArtifact) {
            sb.Append("EMC\n");
        }

        if (img.ClipPath != null) {
            new ContentStreamBuilder(sb)
                .RestoreState();
        }
    }

}
