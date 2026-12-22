namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    /// <summary>
    /// Buffers sized by the image that one encode uses again for every layout it tries. A buffer may be
    /// longer than the image at hand and holds stale values, so each user clears what it relies on.
    /// </summary>
    private sealed class Vp8lWorkspace : IDisposable {
#if NET8_0_OR_GREATER
        // Pooled arrays round up to a power of two, which larger images should not pay for in peak memory.
        private const int MaximumPooledLength = 1 << 20;
#endif
        // Samples and candidates have at most this many pixels, so no buffer has to grow later.
        private readonly int _pixelCount;
        private int[] _heads = Array.Empty<int>();
        private int[] _previous = Array.Empty<int>();
        private int[] _planeCodes = Array.Empty<int>();
        private int _planeCodesWidth;
        private ulong[]? _tokens;
        private ushort[] _lengths = Array.Empty<ushort>();
        private int[] _distances = Array.Empty<int>();
        private double[] _costs = Array.Empty<double>();
        private ushort[] _steps = Array.Empty<ushort>();
        private uint[]? _residuals;

        private uint[]? _greenSource;
        private bool _greenSubtracted;
        private int[] _literals = Array.Empty<int>();
        private uint[] _caches = Array.Empty<uint>();
        private int[] _hits = Array.Empty<int>();

        internal Vp8lWorkspace(int pixelCount) => _pixelCount = pixelCount;

        /// <summary>The subtract-green choice for these pixels, made once however many layouts ask.</summary>
        internal bool ShouldSubtractGreen(uint[] pixels, int width, int height, CancellationToken cancellationToken) {
            if (_greenSource != pixels) {
                _greenSubtracted = ShouldSubtractVp8lGreen(pixels, width, height, cancellationToken);
                _greenSource = pixels;
            }
            return _greenSubtracted;
        }

        internal int[] ClearedHeads(int length) {
            if (_heads.Length < length) Ensure(ref _heads, 1 << GetVp8lMatchHashBits(_pixelCount));
            Array.Clear(_heads, 0, length);
            return _heads;
        }

        internal int[] Previous(int length) => _previous.Length < length ? Ensure(ref _previous, _pixelCount) : _previous;

        internal int[] ClearedLiterals(int length) => Cleared(ref _literals, length);

        internal uint[] ClearedCaches(int length) => Cleared(ref _caches, length);

        internal int[] ClearedHits(int length) => Cleared(ref _hits, length);

        internal ushort[] Lengths(int length) => Ensure(ref _lengths, length);

        internal int[] Distances(int length) => Ensure(ref _distances, length);

        internal double[] Costs(int length) => Ensure(ref _costs, length);

        internal ushort[] Steps(int length) => Ensure(ref _steps, length);

        internal void ReleasePrevious() => Release(ref _previous);

        internal int[] PlaneCodes(int width) {
            if (_planeCodesWidth != width) {
                _planeCodes = CreateVp8lPlaneCodes(width);
                _planeCodesWidth = width;
            }
            return _planeCodes;
        }

        // Tokens and residuals outlive the step that makes them, so they are taken and handed back.
        internal ulong[] TakeTokens(int capacity) {
            ulong[]? tokens = _tokens;
            _tokens = null;
            if (tokens != null && tokens.Length >= capacity) return tokens;
            return Take<ulong>(capacity);
        }

        internal void Return(Vp8lTokens? tokens) {
            if (tokens != null) _tokens = tokens.Release();
        }

        // Residuals always have exactly one element per pixel, because their length is the pixel count.
        internal uint[] TakeResiduals(int length) {
            uint[]? residuals = _residuals;
            _residuals = null;
            return residuals != null && residuals.Length == length ? residuals : new uint[length];
        }

        internal void ReturnResiduals(uint[] residuals) => _residuals = residuals;

        /// <summary>Hands the buffers back; whatever an encode that failed still held is left to the collector.</summary>
        public void Dispose() {
            Release(ref _heads);
            Release(ref _previous);
            Release(ref _lengths);
            Release(ref _distances);
            Release(ref _costs);
            Release(ref _steps);
            Release(ref _literals);
            Release(ref _caches);
            Release(ref _hits);
            ulong[] tokens = _tokens ?? Array.Empty<ulong>();
            _tokens = null;
            Release(ref tokens);
        }

        private static T[] Cleared<T>(ref T[] buffer, int length) {
            Ensure(ref buffer, length);
            Array.Clear(buffer, 0, length);
            return buffer;
        }

        private static T[] Ensure<T>(ref T[] buffer, int length) {
            if (buffer.Length >= length) return buffer;
            Release(ref buffer);
            return buffer = Take<T>(length);
        }

        private static T[] Take<T>(int length) {
#if NET8_0_OR_GREATER
            if (length <= MaximumPooledLength) return System.Buffers.ArrayPool<T>.Shared.Rent(length);
#endif
            return new T[length];
        }

        private static void Release<T>(ref T[] buffer) {
#if NET8_0_OR_GREATER
            if (buffer.Length != 0 && buffer.Length <= MaximumPooledLength) System.Buffers.ArrayPool<T>.Shared.Return(buffer);
#endif
            buffer = Array.Empty<T>();
        }
    }
}
