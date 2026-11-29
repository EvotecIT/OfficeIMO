using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    /// <summary>Gets or sets the displayed image width. Null means no width is stored.</summary>
    public OfficeLength? Width {
        get => ReadDisplayedLength(horizontal: true);
        set => WriteDisplayedLength(value ?? throw new ArgumentNullException(nameof(value)), horizontal: true);
    }

    /// <summary>Gets or sets the displayed image height. Null means no height is stored.</summary>
    public OfficeLength? Height {
        get => ReadDisplayedLength(horizontal: false);
        set => WriteDisplayedLength(value ?? throw new ArgumentNullException(nameof(value)), horizontal: false);
    }

    private OfficeXmlNode ImageFrame => ReadImageFrame(ImageDrawingNode);

    private static OfficeXmlNode ReadImageFrame(OfficeXmlNode drawing) {
        OfficeXmlNode inline = drawing.Child(WordXml.Wp, "inline");
        return inline.IsNone ? drawing.Child(WordXml.Wp, "anchor") : inline;
    }

    private OfficeXmlNode ImagePicture =>
        ImageFrame.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData").Child(WordXml.Pic, "pic");

    private OfficeLength? ReadDisplayedLength(bool horizontal) {
        if (!ImageVmlNode.IsNone) {
            double? pixels = ReadVmlDimension(horizontal ? "width" : "height");
            return pixels.HasValue ? OfficeLength.Pixels(pixels.Value) : null;
        }

        OfficeXmlNode extent = ImageFrame.Child(WordXml.Wp, "extent");
        return extent.Int64Attribute(horizontal ? "cx" : "cy") is long emus ? OfficeLength.Emus(emus) : null;
    }

    private void WriteDisplayedLength(OfficeLength value, bool horizontal) {
        if (!ImageVmlNode.IsNone) {
            WriteVmlDimension(horizontal ? "width" : "height", value.ToPixels());
            return;
        }
        OfficeXmlNode extent = ImageFrame.Child(WordXml.Wp, "extent");
        if (extent.IsNone) return;
        OfficeXmlNode pictureExtent = ImagePicture.Child(WordXml.Pic, "spPr").Child(WordXml.A, "xfrm").Child(WordXml.A, "ext");
        string axis = horizontal ? "cx" : "cy";
        string emus = value.ToEmus().ToString(CultureInfo.InvariantCulture);
        extent.SetAttribute(axis, emus);
        if (!pictureExtent.IsNone) pictureExtent.SetAttribute(axis, emus);
        MarkImageChanged();
    }
}
