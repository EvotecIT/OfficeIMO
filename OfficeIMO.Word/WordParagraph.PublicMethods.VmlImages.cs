using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    /// <summary>Embeds a VML image without disposing the caller's stream.</summary>
    /// <remarks>Dimensions are in points. Omitted dimensions remain absent from the VML style.</remarks>
    internal WordImage InsertImageVml(Stream imageStream, string fileName, double? widthPoints = null,
        double? heightPoints = null, string description = "") {
        WordImageLocation location = WordImage.AddImageToLocation(_document, this, imageStream, fileName,
            widthPoints * 96D / 72D, heightPoints * 96D / 72D);
        string style = "mso-wrap-style:square";
        if (widthPoints.HasValue) style = "width:" + OfficeRoundTripText.Format(widthPoints.Value, CultureInfo.InvariantCulture) + "pt;" + style;
        if (heightPoints.HasValue) style = "height:" + OfficeRoundTripText.Format(heightPoints.Value, CultureInfo.InvariantCulture) + "pt;" + style;
        OfficeXmlNode picture = ParagraphNode.CreateElement(WordXml.W, "pict");
        OfficeXmlNode shape = picture.Append(picture.CreateElement(WordXml.V, "shape"));
        shape.SetAttribute("id", "Image" + Guid.NewGuid().ToString("N"));
        shape.SetAttribute("style", style);
        shape.SetAttribute("type", "#_x0000_t75");
        OfficeXmlNode data = shape.Append(shape.CreateElement(WordXml.V, "imagedata"));
        data.SetAttribute(WordXml.R, "id", location.RelationshipId);
        data.SetAttribute(WordXml.O, "title", Path.GetFileName(fileName));
        picture = AppendInlineDrawing(picture);
        return new WordImage(this, picture.Child(WordXml.V, "shape")) { AltText = description };
    }
}
