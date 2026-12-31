using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    internal static partial class WordDocumentTraversal {
        // A bullet is a few pixels high; anything larger than this is not worth reading for it.
        private const long MaximumPictureBulletBytes = 16L * 1024L * 1024L;

        /// <summary>Reads the picture a list level shows as its bullet, or returns null when the document has none that can be read.</summary>
        internal static byte[]? ReadPictureBullet(WordDocument document, int pictureBulletId) {
            OfficeXmlNode numbering = document.GetNumberingNode(create: false);
            if (numbering.IsNone) return null;
            foreach (OfficeXmlNode bullet in numbering.Children(W, "numPicBullet")) {
                if (bullet.WInt32("numPicBulletId") != pictureBulletId) continue;
                foreach (OfficeXmlNode node in bullet.DescendantElements()) {
                    string? relationshipId = node.Is(WordXml.V, "imagedata") ? node.Attribute(WordXml.R, "id")
                        : node.Is(WordXml.A, "blip") ? node.Attribute(WordXml.R, "embed") : null;
                    if (node.TryGetRelatedImagePartBytes(relationshipId, MaximumPictureBulletBytes, out byte[]? bytes) && bytes is { Length: > 0 })
                        return bytes;
                }
                return null;
            }
            return null;
        }

        /// <summary>
        /// The size in points Word draws a picture bullet at: two points lower than its text size but no lower than two points, in the proportions of
        /// the picture itself, with a width that is never nothing. The size of the shape that holds the picture has no effect.
        /// </summary>
        internal static (double Width, double Height) GetPictureBulletSize(double fontSize, double pictureWidth, double pictureHeight) {
            double height = Math.Max(2D, fontSize - 2D);
            return (Math.Max(0.01D, height * pictureWidth / pictureHeight), height);
        }
    }
}
