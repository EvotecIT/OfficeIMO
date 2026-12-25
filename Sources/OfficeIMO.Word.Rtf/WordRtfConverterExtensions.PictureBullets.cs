using System.Globalization;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    /// <summary>The bullet pictures of the numbering part that RTF can store, by their Word number.</summary>
    private static IReadOnlyDictionary<int, RtfImage> ReadWordPictureBullets(WordDocument document) {
        var pictures = new Dictionary<int, RtfImage>();
        foreach (OfficeXmlNode bullet in document.NumberingNode().ModelChildren("numPicBullet")) {
            if (WordXml.ParseInt32(bullet.WAttr("numPicBulletId")) is not int id || pictures.ContainsKey(id)) continue;
            OfficeXmlNode shape = bullet.DescendantElements().FirstOrDefault(static node => node.Is(WordXml.V, "shape"));
            string? relationship = shape.Exists ? shape.Child(WordXml.V, "imagedata").Attribute(WordXml.R, "id") : null;
            if (relationship == null || document.ReadNumberingImage(relationship, out string? fileName) is not { Length: > 0 } bytes ||
                !TryCreateRtfImagePayload(bytes, fileName, out OfficeImageFormat format, out byte[] payload, out _, out _)) continue;
            string style = shape.Attribute("style") ?? string.Empty;
            pictures.Add(id, new RtfImage(format, payload) { DesiredWidth = ReadPoints("width"), DesiredHeight = ReadPoints("height") });

            OfficeLength? ReadPoints(string name) {
                foreach (string part in style.Split(';')) {
                    string[] pair = part.Split(':');
                    if (pair.Length == 2 && pair[0].Trim() == name && pair[1].Trim() is var value && value.EndsWith("pt", StringComparison.OrdinalIgnoreCase) &&
                        double.TryParse(value.Substring(0, value.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out double points) && points > 0)
                        return OfficeLength.Points(points);
                }
                return null;
            }
        }
        return pictures;
    }

    /// <summary>Writes each bullet picture once into the numbering part and gives the levels their numbers.</summary>
    private sealed class WordPictureBullets {
        private readonly RtfListPictures _pictures;
        private readonly HashSet<int> _written = new HashSet<int>();

        internal WordPictureBullets(RtfDocument source, WordDocument destination, OfficeXmlNode numbering) {
            _pictures = new RtfListPictures(source.EnumerateListLevels());
            for (int index = 0; index < _pictures.Pictures.Count; index++) {
                RtfImage picture = _pictures.Pictures[index];
                if (!TryGetWordImagePayload(picture, out byte[] payload, out string fileName)) continue;
                (double width, double height) = RtfListPictures.GetSize(new RtfListLevel(0, RtfListKind.Bullet) { Picture = picture, PictureNoSize = true }, 0D);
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
                _written.Add(index);
            }
        }

        internal int? GetId(RtfListLevel level) => level.Picture != null && _pictures.IndexOf(level.Picture) is var index && _written.Contains(index) ? index : null;
    }
}
