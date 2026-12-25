namespace OfficeIMO.Rtf;

/// <summary>The distinct bullet pictures of a document, numbered in the order its list levels use them.</summary>
internal sealed class RtfListPictures {
    private readonly List<RtfImage> _pictures = new List<RtfImage>();
    private readonly Dictionary<object, int> _numbers = new Dictionary<object, int>();
    private readonly Dictionary<RtfImage, object> _keys = new Dictionary<RtfImage, object>();
    private readonly Dictionary<byte[], string> _contents = new Dictionary<byte[], string>();

    internal RtfListPictures(IEnumerable<RtfListLevel> levels) {
        foreach (RtfListLevel level in levels) {
            if (level.Picture == null || IndexOf(level.Picture) >= 0) continue;
            _numbers.Add(GetKey(level.Picture), _pictures.Count);
            _pictures.Add(level.Picture);
        }
    }

    internal IReadOnlyList<RtfImage> Pictures => _pictures;

    /// <summary>The number of an equal picture, or -1. Copies of a list level carry copies of its picture.</summary>
    internal int IndexOf(RtfImage picture) => _numbers.TryGetValue(GetKey(picture), out int index) ? index : -1;

    // Thousands of levels can carry pictures, so the bytes are read once per array instead of being compared with every other picture.
    private object GetKey(RtfImage picture) {
        if (_keys.TryGetValue(picture, out object? key)) return key;
        byte[] data = picture.Data;
        if (!_contents.TryGetValue(data, out string? content)) {
            using var hash = System.Security.Cryptography.SHA256.Create();
            _contents.Add(data, content = Convert.ToBase64String(hash.ComputeHash(data)));
        }
        key = (content, picture.Format, picture.AltText, (picture.DesiredWidthTwips, picture.DesiredHeightTwips, picture.SourceWidth, picture.SourceHeight),
            (picture.ScaleXPercent, picture.ScaleYPercent), (picture.CropLeftTwips, picture.CropTopTwips, picture.CropRightTwips, picture.CropBottomTwips));
        _keys.Add(picture, key);
        return key;
    }

    /// <summary>The size of a bullet picture before and after cropping, or null when its scale or crop leaves nothing to show.</summary>
    internal static RtfImageLayout? ResolveLayout(RtfImage picture) {
        OfficeImageInfo? info = null;
        bool declared = (picture.DesiredWidth.HasValue || picture.SourceWidth.HasValue) && (picture.DesiredHeight.HasValue || picture.SourceHeight.HasValue);
        if (!declared) OfficeImageReader.TryIdentifyByContent(picture.Data, null, out info);
        try {
            return picture.ResolveLayoutTwips(info?.Width > 0 ? info.Width * 15d : 240d, info?.Height > 0 ? info.Height * 15d : 240d);
        } catch (InvalidDataException) {
            return null;
        }
    }

    /// <summary>
    /// The size in points a bullet picture takes beside text of the given size: as tall as the capitals with their accents,
    /// the way Word draws it, unless the level asks for the picture's own size.
    /// </summary>
    internal static (double Width, double Height) GetSize(RtfListLevel level, RtfImageLayout layout, double fontSize) {
        double width = layout.VisibleWidthTwips!.Value / 20d, height = layout.VisibleHeightTwips!.Value / 20d;
        double textHeight = fontSize * 0.9D;
        return level.PictureNoSize ? (width, height) : (width * textHeight / height, textHeight);
    }
}
