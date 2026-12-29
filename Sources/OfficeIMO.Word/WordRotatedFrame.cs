using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// Keeps the <c>wp:effectExtent</c> of a turned picture or shape. The frame has the size of the object before it is
/// turned, so Word cuts off or overlaps the corners unless the extent adds the room they need.
/// </summary>
internal static class WordRotatedFrame {
    /// <summary>The room that the corners need at each side: left and right, top and bottom.</summary>
    internal static (long Horizontal, long Vertical) Room(OfficeXmlNode frame, double? degrees) {
        OfficeXmlNode extent = frame.Child(WordXml.Wp, "extent");
        if (degrees is not double angle || extent.Int64Attribute("cx") is not long width || extent.Int64Attribute("cy") is not long height) return default;
        double sine = Math.Abs(Math.Sin(angle * Math.PI / 180D)), cosine = Math.Abs(Math.Cos(angle * Math.PI / 180D));
        // Nearer to upright than to level, Word itself exchanges the width and height of the frame.
        double turned = Math.Abs(angle % 180D);
        (double frameWidth, double frameHeight) = turned is >= 45D and < 135D ? ((double)height, (double)width) : (width, height);
        return (Side(width * cosine + height * sine - frameWidth), Side(width * sine + height * cosine - frameHeight));

        static long Side(double room) => (long)Math.Round(Math.Max(0D, room) / 2D);
    }

    /// <summary>Exchanges the room for the former angle or size; what a shadow or glow needs besides stays.</summary>
    internal static void Update(OfficeXmlNode frame, (long Horizontal, long Vertical) before, (long Horizontal, long Vertical) after) {
        if (before == after) return;
        OfficeXmlNode extent = frame.Child(WordXml.Wp, "extent");
        OfficeXmlNode effect = frame.Child(WordXml.Wp, "effectExtent");
        if (effect.IsNone) effect = frame.InsertBefore(frame.CreateElement(WordXml.Wp, "effectExtent"), extent.NextSibling);
        foreach (string side in new[] { "l", "t", "r", "b" }) {
            (long former, long current) = side is "l" or "r" ? (before.Horizontal, after.Horizontal) : (before.Vertical, after.Vertical);
            long stored = effect.Int64Attribute(side) ?? 0L;
            // Files saved by an earlier version have no room for the angle; what they hold belongs to a shadow or glow.
            // Word rounds the room, so slightly less still counts.
            if (stored < former * 0.9D) former = 0L;
            effect.SetInt64Attribute(side, Math.Max(0L, stored - former) + current);
        }
    }
}
