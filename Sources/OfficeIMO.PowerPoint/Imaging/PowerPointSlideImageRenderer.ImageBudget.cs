using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
        internal sealed class PowerPointEmbeddedImageReadBudget {
            private readonly int _maximumImageBytes;
            private readonly long _maximumTotalBytes;
            // The bytes of each counted picture, which the drawings of the slides share as long as one of them is in use.
            private readonly Dictionary<PowerPointPartRef, WeakReference<byte[]>> _counted = new();
            private long _remainingBytes;
            private Dictionary<PowerPointPartRef, byte[]>? _kept;
            private readonly Dictionary<string, byte[]> _recolored = new(StringComparer.Ordinal);
            private int _remainingRecoloredBytes = 64 * 1024 * 1024;

            internal PowerPointEmbeddedImageReadBudget(int maximumImageBytes, long maximumTotalBytes) {
                _maximumImageBytes = maximumImageBytes;
                _maximumTotalBytes = _remainingBytes = maximumTotalBytes;
            }

            /// <summary>The decoder of the caller for formats that the renderer does not read.</summary>
            internal IOfficeRasterImageCodec? ImageCodec { get; set; }

            private OfficeLimitExceededException TotalExceeded(Exception? inner = null) =>
                new(OfficeLimitOwners.PowerPoint, "MaxTotalEmbeddedImageBytes", _maximumTotalBytes,
                    message: $"The pictures of the presentation exceed MaxTotalEmbeddedImageBytes ({_maximumTotalBytes} bytes).", innerException: inner);

            /// <summary>
            /// Reads an image within the budget, which counts a picture once however many slides show it. While images are kept,
            /// it is not read again either.
            /// </summary>
            internal byte[] Read(PowerPointPartRef part) {
                if (_kept != null && _kept.TryGetValue(part, out byte[]? known)) return known;
                byte[] bytes;
                if (_counted.TryGetValue(part, out WeakReference<byte[]>? used)) {
                    if (used.TryGetTarget(out byte[]? shared)) {
                        bytes = shared;
                    } else {
                        bytes = part.ReadBytes(_maximumImageBytes);
                        used.SetTarget(bytes);
                    }
                } else {
                    if (_remainingBytes <= 0) throw TotalExceeded();
                    try {
                        bytes = part.ReadBytes((int)Math.Min(_maximumImageBytes, _remainingBytes));
                    } catch (InvalidDataException exception) when (_remainingBytes < _maximumImageBytes && OfficeStreamReader.IsSizeLimitException(exception)) {
                        throw TotalExceeded(exception);
                    }
                    _remainingBytes -= bytes.Length;
                    _counted.Add(part, new WeakReference<byte[]>(bytes));
                }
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
        }
}
