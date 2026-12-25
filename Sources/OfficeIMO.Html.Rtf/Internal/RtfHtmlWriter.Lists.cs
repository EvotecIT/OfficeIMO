using System.Globalization;

namespace OfficeIMO.Html;

internal static partial class RtfHtmlWriter {
    private sealed class HtmlListFrame {
        internal HtmlListFrame(RtfListFormatting formatting) => Formatting = formatting;
        internal RtfListFormatting Formatting { get; }
        internal bool ItemOpen { get; set; }
    }

    private static void AppendListParagraph(StringBuilder builder, RtfParagraph paragraph, RtfListMarker marker, List<HtmlListFrame> frames, RtfHtmlExportOptions options, RtfDocument document) {
        if (!marker.IsNumberFormatSupported) options.AddDiagnostic("RtfHtmlListNumberFormatFlattened", "The requested numbering format was represented by decimal marker text.", "Paragraph/List", action: RtfConversionAction.Flattened);
        if (marker.Formatting.Level.PictureIndex.HasValue && marker.Formatting.Level.Picture == null) options.AddDiagnostic("RtfHtmlListPictureFlattened", "The picture bullet was represented by its text marker.", "Paragraph/List", action: RtfConversionAction.Flattened);
        int level = marker.Formatting.LevelIndex;
        while (frames.Count > 0 && (frames[frames.Count - 1].Formatting.LevelIndex > level ||
            (frames[frames.Count - 1].Formatting.LevelIndex == level && !SameList(frames[frames.Count - 1].Formatting, marker.Formatting)))) {
            CloseLastList(builder, frames);
        }
        if (frames.Count == 0 || frames[frames.Count - 1].Formatting.LevelIndex < level) {
            OpenEffectiveList(builder, marker);
            frames.Add(new HtmlListFrame(marker.Formatting));
        } else if (frames[frames.Count - 1].ItemOpen) builder.Append("</li>");
        AppendParagraph(builder, paragraph, options, document, marker, closeListItem: false);
        frames[frames.Count - 1].ItemOpen = true;
    }

    private static bool SameList(RtfListFormatting first, RtfListFormatting second) => first.Identity == second.Identity && first.InstanceId == second.InstanceId &&
        first.Level.Kind == second.Level.Kind && (first.Level.NumberFormatN ?? first.Level.NumberFormat) == (second.Level.NumberFormatN ?? second.Level.NumberFormat);

    private static void OpenEffectiveList(StringBuilder builder, RtfListMarker marker) {
        RtfListLevel level = marker.Formatting.Level;
        if (level.Kind == RtfListKind.Bullet) { builder.Append("<ul>"); return; }
        builder.Append("<ol");
        if (marker.Value != 1) builder.Append(" start=\"").Append(marker.Value.ToString(CultureInfo.InvariantCulture)).Append('"');
        string? type = (level.NumberFormatN ?? level.NumberFormat) switch { 1 => "I", 2 => "i", 3 => "A", 4 => "a", _ => null };
        if (type != null) builder.Append(" type=\"").Append(type).Append('"');
        builder.Append('>');
    }

    /// <summary>The marker takes the face and size of the text beside it, then its own formatting.</summary>
    private static RtfRun ResolveMarkerFormat(RtfDocument document, RtfParagraph paragraph, RtfListMarker marker) {
        RtfRun format = document.GetRunFormatting(paragraph, new RtfRun(string.Empty));
        RtfRun? firstRun = paragraph.Inlines.OfType<RtfRun>().FirstOrDefault(static run => run.Text.Length > 0);
        if (firstRun != null) {
            RtfRun text = document.GetRunFormatting(paragraph, firstRun);
            format.FontId = text.FontId;
            format.FontSize = text.FontSize;
        }
        return RtfListMarkerFormatting.Resolve(document, paragraph, marker, format);
    }

    // Each item repeats its bullet picture, so a small document with a large bullet could otherwise grow without end.
    private const long MaxListPictureCharacters = 32L * 1024 * 1024;

    /// <summary>The bullet picture as an image beside the item, or false when the options or its data allow none.</summary>
    private static bool AppendMarkerPicture(StringBuilder builder, RtfListFormatting formatting, RtfRun format, RtfHtmlExportOptions options) {
        if (formatting.AuthoredPicture is not { } picture) return false;
        RtfListLevel level = formatting.Level;
        if (!options.ListPictureSources.TryGetValue(picture, out string? source))
            options.ListPictureSources.Add(picture, source = ResolveImageSource(picture, options));
        if (source == null) return false;
        long characters = source.Length + (long)(picture.AltText?.Length ?? 0);
        if (RtfListPictures.ResolveLayout(picture) is not { } layout ||
            options.ListPictureCharacters > 0 && options.ListPictureCharacters + characters > MaxListPictureCharacters) {
            options.AddDiagnostic("RtfHtmlListPictureFlattened", "The picture bullet was represented by its text marker.", "Paragraph/List", action: RtfConversionAction.Flattened);
            return false;
        }
        (double width, double height) = RtfListPictures.GetSize(level, layout, format.FontSizePoints ?? 12D);
        options.ListPictureCharacters += characters;
        bool crop = HasImageCrop(picture);
        double zoom = height * 20D / layout.VisibleHeightTwips!.Value;
        if (crop) OpenImageCrop(builder, layout, zoom);
        builder.Append("<img src=\"").Append(EncodeAttribute(source)).Append("\" alt=\"").Append(EncodeAttribute(picture.AltText ?? format.Text)).Append('"');
        if (crop) AppendCroppedImageStyle(builder, picture, layout, zoom);
        else builder.Append(" style=\"width:").Append(FormatPoints(width)).Append("pt;height:").Append(FormatPoints(height)).Append("pt\"");
        builder.Append(crop ? "></span>" : ">");
        return true;
    }

    private static void AppendMarkerStyle(StringBuilder builder, RtfRun format, RtfDocument document) {
        var style = new StringBuilder();
        if (format.Bold) style.Append(";font-weight:bold");
        if (format.Italic) style.Append(";font-style:italic");
        bool underline = format.UnderlineStyle != OfficeTextDecorationStyle.None;
        if (underline || format.Strikethrough)
            style.Append(";text-decoration:").Append(!format.Strikethrough ? "underline" : underline ? "underline line-through" : "line-through");
        if (format.CapsStyle == RtfCapsStyle.SmallCaps) style.Append(";font-variant:small-caps");
        if (TryGetFont(document, format.FontId, out RtfFont? font)) style.Append(";font-family:").Append(FormatFontFamily(font!.Name));
        if (format.FontSizePoints.HasValue) style.Append(";font-size:").Append(FormatPoints(format.FontSizePoints.Value)).Append("pt");
        if (TryGetColor(document, format.ForegroundColorIndex, out RtfColor? color)) style.Append(";color:").Append(FormatColor(color!));
        if (TryGetColor(document, format.HighlightColorIndex, out RtfColor? highlight)) style.Append(";background-color:").Append(FormatColor(highlight!));
        builder.Append(EncodeAttribute(style.ToString()));
    }

    /// <summary>A browser draws plain markers itself; any other text, number format or formatting needs its own element.</summary>
    private static bool RequiresExplicitMarker(RtfParagraph paragraph, RtfListMarker marker, RtfRun format) {
        RtfListLevel level = marker.Formatting.Level;
        if (!marker.IsNumberFormatSupported || (level.NumberFormatN ?? level.NumberFormat) is not (null or >= 0 and <= 4 or 23)) return true;
        if (!marker.Formatting.IsDefined && paragraph.ListText != null) return true;
        if (level.Picture != null) return true;
        RtfRun own = level.MarkerFormat;
        if (own.FontId.HasValue && level.Kind != RtfListKind.Bullet || own.FontSize.HasValue || own.CapsStyle != RtfCapsStyle.None ||
            own.DirectBold == true || own.DirectItalic == true || own.UnderlineStyle != OfficeTextDecorationStyle.None || own.Strikethrough ||
            own.ForegroundColorIndex is > 0 || own.HighlightColorIndex is > 0) return true;
        if (level.Kind == RtfListKind.Bullet) return level.Text != null && format.Text != "\u2022";
        string defaultText = "%" + (marker.Formatting.LevelIndex + 1).ToString(CultureInfo.InvariantCulture) + ".";
        return level.Text != null && level.Text != defaultText;
    }

    private static void CloseLists(StringBuilder builder, List<HtmlListFrame> frames) {
        while (frames.Count > 0) CloseLastList(builder, frames);
    }

    private static void CloseLastList(StringBuilder builder, List<HtmlListFrame> frames) {
        HtmlListFrame frame = frames[frames.Count - 1];
        if (frame.ItemOpen) builder.Append("</li>");
        CloseList(builder, frame.Formatting.Level.Kind);
        frames.RemoveAt(frames.Count - 1);
    }

    private static void AppendListAttributes(StringBuilder builder, RtfParagraph paragraph) {
        if (paragraph.ListKind == RtfListKind.None) {
            return;
        }

        if (paragraph.ListId.HasValue) {
            AppendListIntegerAttribute(builder, "data-officeimo-rtf-list-id", paragraph.ListId.Value);
        }

        if (paragraph.ListDefinitionId.HasValue) {
            AppendListIntegerAttribute(builder, "data-officeimo-rtf-list-definition-id", paragraph.ListDefinitionId.Value);
        }

        if (paragraph.ListLevel.HasValue) {
            AppendListIntegerAttribute(builder, "data-officeimo-rtf-list-level", paragraph.ListLevel.Value);
        }

        string? listText = paragraph.ListText?.ToPlainText();
        if (listText != null) {
            builder.Append(" data-officeimo-rtf-list-text=\"");
            builder.Append(EncodeAttribute(listText));
            builder.Append('"');
        }
    }

    private static void AppendListIntegerAttribute(StringBuilder builder, string name, int value) {
        builder.Append(' ');
        builder.Append(name);
        builder.Append("=\"");
        builder.Append(value.ToString(CultureInfo.InvariantCulture));
        builder.Append('"');
    }
}
