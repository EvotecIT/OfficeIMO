using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    private static void AppendListTableMetadata(StringBuilder builder, RtfDocument document, string newline) {
        if (document.ListDefinitions.Count == 0 && document.ListOverrides.Count == 0) {
            return;
        }

        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        var pictures = new RtfListPictures(document.EnumerateListLevels());
        for (int index = 0; index < pictures.Pictures.Count; index++) {
            string prefix = "picture." + index.ToString(CultureInfo.InvariantCulture);
            RtfImage picture = pictures.Pictures[index];
            AddString(values, prefix + ".format", FormatImageFormat(picture.Format));
            AddString(values, prefix + ".data", Convert.ToBase64String(picture.Data));
            AddNullableInt(values, prefix + ".width", picture.DesiredWidthTwips);
            AddNullableInt(values, prefix + ".height", picture.DesiredHeightTwips);
            AddNullableInt(values, prefix + ".sourceWidth", picture.SourceWidth);
            AddNullableInt(values, prefix + ".sourceHeight", picture.SourceHeight);
            AddNullableInt(values, prefix + ".scaleX", picture.ScaleXPercent);
            AddNullableInt(values, prefix + ".scaleY", picture.ScaleYPercent);
            AddNullableInt(values, prefix + ".cropLeft", picture.CropLeftTwips);
            AddNullableInt(values, prefix + ".cropTop", picture.CropTopTwips);
            AddNullableInt(values, prefix + ".cropRight", picture.CropRightTwips);
            AddNullableInt(values, prefix + ".cropBottom", picture.CropBottomTwips);
            AddString(values, prefix + ".altText", picture.AltText);
        }

        for (int index = 0; index < document.ListDefinitions.Count; index++) {
            AddListDefinition(values, "definition." + index.ToString(CultureInfo.InvariantCulture), document.ListDefinitions[index], pictures);
        }

        for (int index = 0; index < document.ListOverrides.Count; index++) {
            AddListOverride(values, "override." + index.ToString(CultureInfo.InvariantCulture), document.ListOverrides[index], pictures);
        }

        builder.Append(newline);
        builder.Append("<meta name=\"officeimo-rtf-lists\" content=\"");
        builder.Append(EncodeAttribute(RtfHtmlMetadataCodec.Encode(values)));
        builder.Append("\">");
    }

    private static void AddListDefinition(Dictionary<string, string> values, string prefix, RtfListDefinition definition, RtfListPictures pictures) {
        AddInt(values, prefix + ".id", definition.Id);
        AddNullableInt(values, prefix + ".templateId", definition.TemplateId);
        AddString(values, prefix + ".name", definition.Name);
        AddInt(values, prefix + ".level.count", definition.Levels.Count);
        for (int index = 0; index < definition.Levels.Count; index++) {
            AddListLevel(values, prefix + ".level." + index.ToString(CultureInfo.InvariantCulture), definition.Levels[index], pictures);
        }
    }

    private static void AddListLevel(Dictionary<string, string> values, string prefix, RtfListLevel level, RtfListPictures pictures) {
        AddEnum(values, prefix + ".kind", (RtfListKind?)level.Kind);
        AddNullableInt(values, prefix + ".numberFormat", level.NumberFormat);
        AddNullableInt(values, prefix + ".numberFormatN", level.NumberFormatN);
        AddEnum(values, prefix + ".alignment", level.Alignment);
        AddEnum(values, prefix + ".alignmentN", level.AlignmentN);
        AddEnum(values, prefix + ".followCharacter", level.FollowCharacter);
        AddNullableInt(values, prefix + ".startAt", level.StartAt);
        AddNullableInt(values, prefix + ".spaceTwips", level.SpaceTwips);
        AddNullableInt(values, prefix + ".indentTwips", level.IndentTwips);
        AddNullableBool(values, prefix + ".legalNumbering", level.LegalNumbering);
        AddNullableBool(values, prefix + ".noRestart", level.NoRestart);
        AddNullableInt(values, prefix + ".pictureIndex", level.Picture != null ? pictures.IndexOf(level.Picture) : pictures.Pictures.Count == 0 ? level.PictureIndex : null);
        AddBool(values, prefix + ".pictureNoSize", level.PictureNoSize);
        AddString(values, prefix + ".text", level.Text);
        AddString(values, prefix + ".numbers", level.Numbers);
        AddNullableInt(values, prefix + ".leftIndentTwips", level.LeftIndentTwips);
        AddNullableInt(values, prefix + ".firstLineIndentTwips", level.FirstLineIndentTwips);
        RtfRun marker = level.MarkerFormat;
        AddNullableInt(values, prefix + ".marker.font", marker.FontId);
        AddNullableDouble(values, prefix + ".marker.size", marker.FontSizePoints);
        AddNullableInt(values, prefix + ".marker.color", marker.ForegroundColorIndex);
        AddNullableInt(values, prefix + ".marker.highlight", marker.HighlightColorIndex);
        AddNullableBool(values, prefix + ".marker.bold", marker.DirectBold);
        AddNullableBool(values, prefix + ".marker.italic", marker.DirectItalic);
        AddEnum(values, prefix + ".marker.underline", marker.DirectUnderlineStyle);
        AddBool(values, prefix + ".marker.strike", marker.Strikethrough);
        AddEnum(values, prefix + ".marker.caps", marker.CapsStyle == RtfCapsStyle.None ? (RtfCapsStyle?)null : marker.CapsStyle);
    }

    private static void AddListOverride(Dictionary<string, string> values, string prefix, RtfListOverride listOverride, RtfListPictures pictures) {
        AddInt(values, prefix + ".id", listOverride.Id);
        AddInt(values, prefix + ".listId", listOverride.ListId);
        AddNullableInt(values, prefix + ".overrideCount", listOverride.OverrideCount);
        AddInt(values, prefix + ".levelOverride.count", listOverride.LevelOverrides.Count);
        for (int index = 0; index < listOverride.LevelOverrides.Count; index++) {
            AddListLevelOverride(values, prefix + ".levelOverride." + index.ToString(CultureInfo.InvariantCulture), listOverride.LevelOverrides[index], pictures);
        }
    }

    private static void AddListLevelOverride(Dictionary<string, string> values, string prefix, RtfListLevelOverride levelOverride, RtfListPictures pictures) {
        AddNullableInt(values, prefix + ".levelIndex", levelOverride.LevelIndex);
        AddNullableBool(values, prefix + ".overrideFormat", levelOverride.OverrideFormat);
        AddNullableBool(values, prefix + ".overrideStartAt", levelOverride.OverrideStartAt);
        AddNullableInt(values, prefix + ".startAt", levelOverride.StartAt);
        if (levelOverride.Formatting != null) AddListLevel(values, prefix + ".formatting", levelOverride.Formatting, pictures);
    }
}
