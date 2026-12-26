namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    private static bool HasImageCrop(RtfImage image) => image.CropLeftTwips.GetValueOrDefault() != 0 || image.CropTopTwips.GetValueOrDefault() != 0 || image.CropRightTwips.GetValueOrDefault() != 0 || image.CropBottomTwips.GetValueOrDefault() != 0;

    /// <summary>Opens the box that shows only the visible part of a cropped picture.</summary>
    private static void OpenImageCrop(StringBuilder builder, RtfImageLayout layout, double zoom = 1d) =>
        builder.Append("<span style=\"display:inline-block;position:relative;overflow:hidden;vertical-align:bottom;width:")
            .Append(FormatPoints(layout.VisibleWidthTwips!.Value * zoom / 20d)).Append("pt;height:")
            .Append(FormatPoints(layout.VisibleHeightTwips!.Value * zoom / 20d)).Append("pt\">");

    /// <summary>Places the whole picture so that its visible part fills the box.</summary>
    private static void AppendCroppedImageStyle(StringBuilder builder, RtfImage image, RtfImageLayout layout, double zoom = 1d) =>
        builder.Append(" style=\"position:absolute;max-width:none;left:").Append(FormatPoints(-(image.CropLeftTwips ?? 0) * layout.ScaleX * zoom / 20d))
            .Append("pt;top:").Append(FormatPoints(-(image.CropTopTwips ?? 0) * layout.ScaleY * zoom / 20d))
            .Append("pt;width:").Append(FormatPoints(layout.WidthTwips!.Value * layout.ScaleX * zoom / 20d))
            .Append("pt;height:").Append(FormatPoints(layout.HeightTwips!.Value * layout.ScaleY * zoom / 20d)).Append("pt\"");

    private static void AppendImageMetadata(StringBuilder builder, RtfImage image) {
        var values = new Dictionary<string, string> { ["version"] = "1" };
        AddNullableInt(values, "SourceWidth", image.SourceWidth);
        AddNullableInt(values, "SourceHeight", image.SourceHeight);
        AddNullableInt(values, "DesiredWidthTwips", image.DesiredWidthTwips);
        AddNullableInt(values, "DesiredHeightTwips", image.DesiredHeightTwips);
        AddNullableInt(values, "ScaleXPercent", image.ScaleXPercent);
        AddNullableInt(values, "ScaleYPercent", image.ScaleYPercent);
        AddNullableInt(values, "CropLeftTwips", image.CropLeftTwips);
        AddNullableInt(values, "CropTopTwips", image.CropTopTwips);
        AddNullableInt(values, "CropRightTwips", image.CropRightTwips);
        AddNullableInt(values, "CropBottomTwips", image.CropBottomTwips);
        builder.Append(" data-officeimo-rtf-picture=\"").Append(EncodeAttribute(RtfHtmlMetadataCodec.Encode(values))).Append('"');
    }
}
