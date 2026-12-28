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

            internal PowerPointEmbeddedImageReadBudget(int maximumImageBytes, long maximumTotalBytes) {
                _maximumImageBytes = maximumImageBytes;
                _remainingBytes = maximumTotalBytes;
            }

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
