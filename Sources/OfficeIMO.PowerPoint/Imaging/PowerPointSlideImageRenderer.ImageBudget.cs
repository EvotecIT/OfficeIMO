using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
        internal sealed class PowerPointEmbeddedImageReadBudget {
            private readonly int _maximumImageBytes;
            private long _remainingBytes;
            private Dictionary<PowerPointPartRef, byte[]>? _kept;
            private readonly Dictionary<string, byte[]> _recolored = new(StringComparer.Ordinal);
            private int _remainingRecoloredBytes = 64 * 1024 * 1024;

            internal PowerPointEmbeddedImageReadBudget(int maximumImageBytes, long maximumTotalBytes) {
                _maximumImageBytes = maximumImageBytes;
                _remainingBytes = maximumTotalBytes;
            }

            /// <summary>The decoder of the caller for formats that the renderer does not read.</summary>
            internal IOfficeRasterImageCodec? ImageCodec { get; set; }

            internal bool IsExhausted => _remainingBytes <= 0;
            internal int GetBackgroundReadLimit() => IsExhausted ? 1 : GetNextReadLimit();

            internal int GetNextReadLimit() {
                if (_remainingBytes <= 0) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxTotalEmbeddedImageBytes", null, message: "The aggregate embedded-image byte limit was exceeded.");
                }
                return (int)Math.Min(_maximumImageBytes, Math.Min(int.MaxValue, _remainingBytes));
            }

            /// <summary>Reads an image within the budget, or returns it again without a charge while images are kept.</summary>
            internal byte[] Read(PowerPointPartRef part) {
                if (_kept != null && _kept.TryGetValue(part, out byte[]? known)) return known;
                byte[] bytes = part.ReadBytes(GetNextReadLimit());
                Consume(bytes.Length);
                if (_kept != null) _kept[part] = bytes;
                return bytes;
            }

            /// <summary>
            /// Changes the colors of a picture, or returns the result of the same changes to the same picture again.
            /// A logo on a layout or master would otherwise be decoded and encoded for every slide.
            /// </summary>
            internal byte[]? Recolor(byte[] image, OfficePictureColorEffects effects, CancellationToken token) {
                using var sha = System.Security.Cryptography.SHA256.Create();
                string key = Convert.ToBase64String(sha.ComputeHash(image)) + effects.Key;
                if (_recolored.TryGetValue(key, out byte[]? known)) return known;
                byte[]? result = effects.Apply(image, token);
                if (result != null && result.Length <= _remainingRecoloredBytes) {
                    _remainingRecoloredBytes -= result.Length;
                    _recolored[key] = result;
                }
                return result;
            }

            /// <summary>Runs work that draws the same images more than once and reads each of them once.</summary>
            internal void KeepImages(Action work) {
                if (_kept != null) {
                    work();
                    return;
                }
                _kept = new Dictionary<PowerPointPartRef, byte[]>();
                try { work(); } finally { _kept = null; }
            }

            internal void Consume(int bytes) {
                if (bytes < 0 || bytes > _remainingBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxTotalEmbeddedImageBytes", null, message: "The aggregate embedded-image byte limit was exceeded.");
                }
                _remainingBytes -= bytes;
            }
        }
}
