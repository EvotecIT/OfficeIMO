using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    /// <summary>Preserves the original picture's placement while its cropped frame changes.</summary>
    private (long X, long Y)? GetPhysicalCropAnchorPosition(int? left, int? top, int? right, int? bottom,
        long width, long height) {
        OfficeXmlNode anchor = ImageDrawingNode.Child(WordXml.Wp, "anchor");
        if (anchor.IsNone) return null;
        double oldWidth = ((double?)Width?.ToEmus())!.Value, oldHeight = ((double?)Height?.ToEmus())!.Value;
        double sourceWidth = oldWidth / VisibleCropFraction(CropLeftPercentage, CropRightPercentage);
        double sourceHeight = oldHeight / VisibleCropFraction(CropTopPercentage, CropBottomPercentage);
        double dx = ((left ?? 0D) - (CropLeftPercentage ?? 0D) - (right ?? 0D) + (CropRightPercentage ?? 0D))
            / CropPercentageUnits * sourceWidth / 2D;
        double dy = ((top ?? 0D) - (CropTopPercentage ?? 0D) - (bottom ?? 0D) + (CropBottomPercentage ?? 0D))
            / CropPercentageUnits * sourceHeight / 2D;
        if (HorizontalFlip == true) dx = -dx;
        if (VerticalFlip == true) dy = -dy;
        double angle = (Rotation ?? 0) * Math.PI / 180D;
        double deltaX = Math.Cos(angle) * dx - Math.Sin(angle) * dy + (oldWidth - width) / 2D;
        double deltaY = Math.Sin(angle) * dx + Math.Cos(angle) * dy + (oldHeight - height) / 2D;
        // Native Word crops the transformed source about its center, then updates the frame origin.
        if (WordXml.ParseBoolean(anchor.Attribute("simplePos")) == true) {
            OfficeXmlNode point = anchor.Child(WordXml.Wp, "simplePos");
            long x = point.Int64Attribute("x") ?? throw InvalidPhysicalCropAnchor();
            long y = point.Int64Attribute("y") ?? throw InvalidPhysicalCropAnchor();
            return (AddPhysicalCropOffset(x, deltaX), AddPhysicalCropOffset(y, deltaY));
        }
        double horizontal = GetPhysicalCropAxisOffset(anchor.Child(WordXml.Wp, "positionH"), true, oldWidth);
        double vertical = GetPhysicalCropAxisOffset(anchor.Child(WordXml.Wp, "positionV"), false, oldHeight);
        return (AddPhysicalCropOffset(horizontal, deltaX), AddPhysicalCropOffset(vertical, deltaY));
    }

    private double GetPhysicalCropAxisOffset(OfficeXmlNode position, bool horizontal, double frameExtent) {
        if (position.IsNone || position.SelectedChildren().Any(child =>
                !child.Is(WordXml.Wp, "posOffset") && !child.Is(WordXml.Wp, "align")))
            throw InvalidPhysicalCropAnchor();
        OfficeXmlNode offset = position.Child(WordXml.Wp, "posOffset");
        OfficeXmlNode alignment = position.Child(WordXml.Wp, "align");
        if (!offset.IsNone) {
            if (!alignment.IsNone || ReadPositionOffset(offset) is not OfficeLength length) throw InvalidPhysicalCropAnchor();
            return length.ToEmus();
        }
        if (alignment.IsNone) throw InvalidPhysicalCropAnchor();
        string reference = position.Attribute("relativeFrom") ?? throw InvalidPhysicalCropAnchor();
        double area = GetPhysicalCropAlignmentArea(reference, horizontal);
        return alignment.InnerText switch {
            "left" when horizontal => 0D,
            "top" when !horizontal => 0D,
            "center" => (area - frameExtent) / 2D,
            "right" when horizontal => area - frameExtent,
            "bottom" when !horizontal => area - frameExtent,
            _ => throw InvalidPhysicalCropAnchor()
        };
    }

    private double GetPhysicalCropAlignmentArea(string reference, bool horizontal) {
        OfficeXmlNode paragraph = OccurrenceNode.AncestorOrSelf(WordXml.W, "p");
        WordSection? section = paragraph.IsNone ? null : WordParagraph.Wrap(_document, paragraph).GetBodySection();
        if (section == null && _document.Sections.Count == 1) section = _document.Sections[0];
        if (section == null) throw InvalidPhysicalCropAnchor();
        OfficeXmlNode sectionNode = section.SectionNode;
        OfficeXmlNode page = sectionNode.WChild("pgSz");
        double pageExtent = page.WInt32(horizontal ? "w" : "h") ?? 0D;
        if (!IsPositiveFiniteCropValue(pageExtent)) throw InvalidPhysicalCropAnchor();
        if (reference == "page") return pageExtent * 635D;
        // Alignment to a margin can be read from section geometry. Line and character alignment require pagination.
        OfficeXmlNode margins = sectionNode.WChild("pgMar");
        OfficeXmlNode settings = WordPackageView.For(_document).Main?.FirstPart(WordPackageView.SettingsRelationshipType)?.Root ?? default;
        if (margins.WInt32("gutter") > 0 || settings.WChild("mirrorMargins").OnOff() == true)
            throw InvalidPhysicalCropAnchor();
        double first = horizontal ? checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())) : checked((int?)(section.PageSetup.Margins.Top?.ToTwips())) ?? 0D;
        double last = horizontal ? checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())) : checked((int?)(section.PageSetup.Margins.Bottom?.ToTwips())) ?? 0D;
        if (reference == "column" && horizontal) {
            OfficeXmlNode columns = sectionNode.WChild("cols");
            if (columns.WInt32("num") > 1 || columns.WElements("col").Skip(1).Any()) throw InvalidPhysicalCropAnchor();
            reference = "margin";
        }
        double extent = reference switch {
            "margin" => pageExtent - first - last,
            "leftMargin" when horizontal => first,
            "rightMargin" when horizontal => last,
            "topMargin" when !horizontal => first,
            "bottomMargin" when !horizontal => last,
            _ => throw InvalidPhysicalCropAnchor()
        };
        if (!IsPositiveFiniteCropValue(extent)) throw InvalidPhysicalCropAnchor();
        return extent * 635D;
    }

    private static long AddPhysicalCropOffset(double original, double delta) {
        double value = Math.Round(original + delta, MidpointRounding.AwayFromZero);
        if (double.IsNaN(value) || double.IsInfinity(value) || value < int.MinValue || value > int.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(delta), "The cropped image position must fit the DrawingML anchor range.");
        return checked((long)value);
    }

    private void ApplyPhysicalCropAnchorPosition((long X, long Y)? position) {
        if (!position.HasValue) return;
        OfficeXmlNode anchor = ImageDrawingNode.Child(WordXml.Wp, "anchor");
        if (WordXml.ParseBoolean(anchor.Attribute("simplePos")) == true) {
            OfficeXmlNode point = anchor.Child(WordXml.Wp, "simplePos");
            point.SetInt64Attribute("x", position.Value.X);
            point.SetInt64Attribute("y", position.Value.Y);
        } else {
            ReplaceOffset(anchor.Child(WordXml.Wp, "positionH"), position.Value.X);
            ReplaceOffset(anchor.Child(WordXml.Wp, "positionV"), position.Value.Y);
        }
        MarkImageChanged();

        static void ReplaceOffset(OfficeXmlNode axis, long value) {
            axis.RemoveChildren(WordXml.Wp, "align");
            axis.RemoveChildren(WordXml.Wp, "posOffset");
            Add(axis, WordXml.Wp, "posOffset").SetInnerText(value.ToString(CultureInfo.InvariantCulture));
        }
    }

    private static InvalidOperationException InvalidPhysicalCropAnchor() => new InvalidOperationException(
        "Physical cropping requires explicit image offsets or page/margin alignment that can be resolved from the section. Use raw percentage crop properties when position requires pagination.");
}
