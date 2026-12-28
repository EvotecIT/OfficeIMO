using System.Globalization;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    // Far more than a picture beside a line of text needs, and small enough that a crafted document cannot exhaust memory.
    private const long MaxPictureBulletBytes = 16L * 1024 * 1024;

    // For all bullets together. A picture counts again for each size or crop, since RTF stores it once for each.
    private const long MaxPictureBulletTotalBytes = 64L * 1024 * 1024;

    // The largest picture size that RTF readers accept, 32767 twips.
    private const double MaxPictureBulletPoints = 32767D / 20D;

    /// <summary>The bullet pictures of the numbering part that RTF can store and their positions, by their Word number.</summary>
    /// <param name="document">The Word document.</param>
    /// <param name="colorNotes">Receives what to report about pictures with approximated colors, by their Word number.</param>
    private static IReadOnlyDictionary<int, (RtfImage Picture, int Index)> ReadWordPictureBullets(WordDocument document, IDictionary<int, string>? colorNotes = null) {
        var pictures = new Dictionary<int, RtfImage>();
        var payloads = new Dictionary<string, (OfficeImageFormat Format, byte[] Data, string? ColorNote)?>(StringComparer.Ordinal);
        var layouts = new HashSet<(string, OfficeLength?, OfficeLength?, OfficeLength?, OfficeLength?, OfficeLength?, OfficeLength?)>();
        var used = new HashSet<string>(StringComparer.Ordinal);
        long remaining = MaxPictureBulletTotalBytes;
        foreach (OfficeXmlNode bullet in document.NumberingNode().ModelChildren("numPicBullet")) {
            if (WordXml.ParseInt32(bullet.WAttr("numPicBulletId")) is not int id || pictures.ContainsKey(id)) continue;
            OfficeXmlNode shape = bullet.DescendantElements().FirstOrDefault(static node => node.Is(WordXml.V, "shape"));
            OfficeXmlNode data = shape.Exists ? shape.Child(WordXml.V, "imagedata") : default;
            string? relationship = data.Exists ? data.Attribute(WordXml.R, "id") : null;
            if (relationship == null || ReadPayload(relationship) is not { } payload) continue;
            var picture = new RtfImage(payload.Format, payload.Data);
            string? style = shape.Attribute("style");
            if (!TryUncrop("width", "cropleft", "cropright", out (OfficeLength? Whole, OfficeLength? Near, OfficeLength? Far) across) ||
                !TryUncrop("height", "croptop", "cropbottom", out (OfficeLength? Whole, OfficeLength? Near, OfficeLength? Far) down)) continue;
            (picture.DesiredWidth, picture.CropLeft, picture.CropRight) = across;
            (picture.DesiredHeight, picture.CropTop, picture.CropBottom) = down;
            var layout = (relationship, picture.DesiredWidth, picture.CropLeft, picture.CropRight, picture.DesiredHeight, picture.CropTop, picture.CropBottom);
            if (!layouts.Contains(layout)) {
                // Reading the picture paid for its first layout.
                long cost = used.Contains(relationship) ? payload.Data.LongLength : 0L;
                if (cost > remaining) continue;
                remaining -= cost;
                used.Add(relationship);
                layouts.Add(layout);
            }
            pictures.Add(id, picture);
            if (payload.ColorNote != null) colorNotes?.Add(id, payload.ColorNote);

            // The shape has the visible size, while RTF states the whole picture and what is cut off, or added by a negative crop.
            bool TryUncrop(string name, string near, string far, out (OfficeLength? Whole, OfficeLength? Near, OfficeLength? Far) size) {
                size = default;
                if (WordVmlImageGeometry.ReadDimension(style, name) is not { } pixels || pixels <= 0D) return true;
                double first = ReadVmlCrop(data, near), second = ReadVmlCrop(data, far);
                double whole = pixels * 0.75D / (1D - first - second);
                if (!(whole > 0D && whole <= MaxPictureBulletPoints && Math.Abs(whole * first) <= MaxPictureBulletPoints && Math.Abs(whole * second) <= MaxPictureBulletPoints)) return false;
                size = (OfficeLength.Points(whole), Cut(first), Cut(second));
                return true;

                OfficeLength? Cut(double share) => share != 0D ? OfficeLength.Points(whole * share) : null;
            }
        }
        return pictures.OrderBy(static item => item.Key).Select(static (item, index) => (item.Key, item.Value, Index: index))
            .ToDictionary(static item => item.Key, static item => (item.Value, item.Index));

        (OfficeImageFormat Format, byte[] Data, string? ColorNote)? ReadPayload(string relationship) {
            if (payloads.TryGetValue(relationship, out (OfficeImageFormat, byte[], string?)? known)) return known;
            if (remaining <= 0L) return null;
            byte[]? bytes = document.ReadNumberingImage(relationship, MaxPictureBulletBytes, out string? fileName);
            if (bytes is { Length: > 0 } && TryCreateRtfImagePayload(bytes, fileName, out OfficeImageFormat format, out byte[] data, out _, out _, out string? colorNote)) {
                if (data.LongLength <= remaining) known = (format, data, colorNote);
                remaining -= data.LongLength;
            } else if (fileName != null) remaining -= bytes?.LongLength ?? MaxPictureBulletBytes; // Reading an unusable picture costs as much.
            payloads.Add(relationship, known);
            return known;
        }
    }

    /// <summary>A VML crop: a share of the picture, or 65536ths of it with the suffix f.</summary>
    private static double ReadVmlCrop(OfficeXmlNode data, string name) {
        string text = data.Attribute(name)?.Trim() ?? string.Empty;
        bool fixedPoint = text.EndsWith("f", StringComparison.OrdinalIgnoreCase);
        if (fixedPoint) text = text.Substring(0, text.Length - 1);
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? fixedPoint ? value / 65536D : value : 0D;
    }

    private static bool TryGetWordPictureBullet(RtfImage picture, out byte[] payload, out string fileName, out RtfImageLayout? layout) {
        layout = null;
        return TryGetWordImagePayload(picture, out payload, out fileName) && (layout = RtfListPictures.ResolveLayout(picture)) != null;
    }

    /// <summary>Writes each bullet picture once into the numbering part and gives the levels their numbers.</summary>
    private sealed class WordPictureBullets {
        private readonly RtfListPictures _pictures;
        private readonly HashSet<int> _written = new HashSet<int>();

        internal WordPictureBullets(RtfDocument source, WordDocument destination, OfficeXmlNode numbering) {
            _pictures = new RtfListPictures(source.EnumerateListLevels());
            for (int index = 0; index < _pictures.Pictures.Count; index++) {
                RtfImage picture = _pictures.Pictures[index];
                if (!TryGetWordPictureBullet(picture, out byte[] payload, out string fileName, out RtfImageLayout? layout)) continue;
                double width = layout!.VisibleWidthTwips!.Value / 20D, height = layout.VisibleHeightTwips!.Value / 20D;
                OfficeImageReader.TryValidateContent(payload, fileName, out OfficeImageInfo info);
                string relationship;
                using (var stream = new MemoryStream(payload, writable: false)) relationship = destination.AddNumberingPicture(stream, info.Format);

                OfficeXmlNode bullet = numbering.Append(numbering.CreateElement(WordXml.W, "numPicBullet"));
                bullet.SetAttribute(WordXml.W, "numPicBulletId", FormatInt(index));
                OfficeXmlNode shape = bullet.Append(bullet.CreateElement(WordXml.W, "pict"));
                shape = shape.Append(shape.CreateElement(WordXml.V, "shape"));
                shape.SetAttribute("style", "width:" + width.ToString("0.##", CultureInfo.InvariantCulture) + "pt;height:" + height.ToString("0.##", CultureInfo.InvariantCulture) + "pt");
                OfficeXmlNode data = shape.Append(shape.CreateElement(WordXml.V, "imagedata"));
                data.SetAttribute(WordXml.R, "id", relationship);
                SetCrop("cropleft", picture.CropLeftTwips, layout.WidthTwips!.Value);
                SetCrop("croptop", picture.CropTopTwips, layout.HeightTwips!.Value);
                SetCrop("cropright", picture.CropRightTwips, layout.WidthTwips.Value);
                SetCrop("cropbottom", picture.CropBottomTwips, layout.HeightTwips.Value);
                _written.Add(index);

                // VML states a crop as a share of the picture in 65536ths.
                void SetCrop(string name, int? twips, double whole) {
                    if (twips.GetValueOrDefault() != 0) data.SetAttribute(name, Math.Round(twips!.Value * 65536D / whole).ToString("0", CultureInfo.InvariantCulture) + "f");
                }
            }
        }

        internal int? GetId(RtfListLevel level) => level.Picture != null && _pictures.IndexOf(level.Picture) is var index && _written.Contains(index) ? index : null;
    }
}
