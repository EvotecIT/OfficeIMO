using System.Globalization;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    // Far more than a picture beside a line of text needs, and small enough that a crafted document cannot exhaust memory.
    private const long MaxPictureBulletBytes = 16L * 1024 * 1024;

    /// <summary>The bullet pictures of the numbering part that RTF can store, by their Word number.</summary>
    private static IReadOnlyDictionary<int, RtfImage> ReadWordPictureBullets(WordDocument document) {
        var pictures = new Dictionary<int, RtfImage>();
        foreach (OfficeXmlNode bullet in document.NumberingNode().ModelChildren("numPicBullet")) {
            if (WordXml.ParseInt32(bullet.WAttr("numPicBulletId")) is not int id || pictures.ContainsKey(id)) continue;
            OfficeXmlNode shape = bullet.DescendantElements().FirstOrDefault(static node => node.Is(WordXml.V, "shape"));
            OfficeXmlNode data = shape.Exists ? shape.Child(WordXml.V, "imagedata") : default;
            string? relationship = data.Exists ? data.Attribute(WordXml.R, "id") : null;
            if (relationship == null || document.ReadNumberingImage(relationship, MaxPictureBulletBytes, out string? fileName) is not { Length: > 0 } bytes ||
                !TryCreateRtfImagePayload(bytes, fileName, out OfficeImageFormat format, out byte[] payload, out _, out _)) continue;
            var picture = new RtfImage(format, payload);
            string? style = shape.Attribute("style");
            if (ReadCrop("cropleft", "cropright") is { } across) (picture.DesiredWidth, picture.CropLeft, picture.CropRight) = Uncrop("width", across);
            if (ReadCrop("croptop", "cropbottom") is { } down) (picture.DesiredHeight, picture.CropTop, picture.CropBottom) = Uncrop("height", down);
            pictures.Add(id, picture);

            (double Near, double Far)? ReadCrop(string near, string far) =>
                WordImageOptimizationInventory.TryVmlCrop(data, near, out double first) && WordImageOptimizationInventory.TryVmlCrop(data, far, out double second) &&
                first + second < 1D ? (first, second) : (0D, 0D);

            // The shape has the visible size, while RTF states the whole picture and what is cut off.
            (OfficeLength?, OfficeLength?, OfficeLength?) Uncrop(string name, (double Near, double Far) crop) {
                if (WordVmlImageGeometry.ReadDimension(style, name) is not { } pixels || pixels <= 0D) return default;
                double whole = pixels * 0.75D / (1D - crop.Near - crop.Far);
                return (OfficeLength.Points(whole), Cut(crop.Near), Cut(crop.Far));

                OfficeLength? Cut(double share) => share > 0D ? OfficeLength.Points(whole * share) : null;
            }
        }
        return pictures;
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
