namespace OfficeIMO.Rtf;

/// <summary>The distinct bullet pictures of a document, numbered in the order its list levels use them.</summary>
internal sealed class RtfListPictures {
    private readonly List<RtfImage> _pictures = new List<RtfImage>();

    internal RtfListPictures(IEnumerable<RtfListLevel> levels) {
        foreach (RtfListLevel level in levels) {
            if (level.Picture != null && IndexOf(level.Picture) < 0) _pictures.Add(level.Picture);
        }
    }

    internal IReadOnlyList<RtfImage> Pictures => _pictures;

    /// <summary>The number of an equal picture, or -1. Copies of a list level carry copies of its picture.</summary>
    internal int IndexOf(RtfImage picture) => _pictures.FindIndex(item => ReferenceEquals(item, picture) ||
        item.Format == picture.Format && item.DesiredWidthTwips == picture.DesiredWidthTwips && item.DesiredHeightTwips == picture.DesiredHeightTwips &&
        item.Data.AsSpan().SequenceEqual(picture.Data));

    /// <summary>
    /// The size in points a bullet picture takes beside text of the given size: as tall as the capitals with their accents,
    /// the way Word draws it, unless the level asks for the picture's own size.
    /// </summary>
    internal static (double Width, double Height) GetSize(RtfListLevel level, double fontSize) {
        OfficeImageReader.TryValidateContent(level.Picture!.Data, null, out OfficeImageInfo? info);
        RtfImageLayout layout = level.Picture.ResolveLayoutTwips(info?.Width > 0 ? info.Width * 15d : 240d, info?.Height > 0 ? info.Height * 15d : 240d);
        double width = layout.VisibleWidthTwips!.Value / 20d, height = layout.VisibleHeightTwips!.Value / 20d;
        double textHeight = fontSize * 0.9D;
        return level.PictureNoSize ? (width, height) : (width * textHeight / height, textHeight);
    }
}
