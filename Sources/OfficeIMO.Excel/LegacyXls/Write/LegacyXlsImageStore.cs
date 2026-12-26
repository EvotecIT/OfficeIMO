using OfficeIMO.Drawing.Binary;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>The images of a workbook. A picture used several times is stored once.</summary>
    internal sealed class LegacyXlsImageStore {
        /// <summary>The store states its image count in twelve bits.</summary>
        internal const int MaximumImages = 4095;

        private readonly List<Image> _images = new();
        private readonly Dictionary<string, int> _indexes = new(StringComparer.Ordinal);

        internal bool IsFull => _images.Count >= MaximumImages;

        /// <summary>Stores the image, or counts another use of it. Returns its one-based index, or 0 when BIFF8 can't hold this kind of image or another image.</summary>
        internal int Add(byte[] bytes, string contentType) {
            string key;
            using (var hash = System.Security.Cryptography.SHA256.Create()) key = contentType + ":" + Convert.ToBase64String(hash.ComputeHash(bytes));
            if (!_indexes.TryGetValue(key, out int index)) {
                if (IsFull) return 0;
                try {
                    // Checks the format and its header before the picture counts as saved.
                    OfficeArtBlipStoreEntryWriter.CreateBlipRecord(bytes, contentType);
                } catch (Exception exception) when (exception is NotSupportedException or ArgumentException or OverflowException) {
                    return 0;
                }
                _images.Add(new Image(bytes, contentType));
                _indexes.Add(key, index = _images.Count);
            }
            _images[index - 1].Uses++;
            return index;
        }

        internal byte[] BuildContainer() => _images.Count == 0 ? Array.Empty<byte>()
            : BuildOfficeArtRecord(0xf001, checked((ushort)_images.Count), version: 0x0f,
                Combine(_images.Select(image => OfficeArtBlipStoreEntryWriter.CreateEmbedded(image.Bytes, image.ContentType, image.Uses)).ToArray()));

        private sealed class Image {
            internal Image(byte[] bytes, string contentType) {
                Bytes = bytes;
                ContentType = contentType;
            }

            internal byte[] Bytes { get; }
            internal string ContentType { get; }
            internal uint Uses { get; set; }
        }
    }
}
