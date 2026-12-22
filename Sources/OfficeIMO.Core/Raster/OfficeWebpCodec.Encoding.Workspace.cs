namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    /// <summary>
    /// Buffers sized by the image that one encode uses again for every layout it tries. A buffer may be
    /// longer than the image at hand and holds stale values, so each user clears what it relies on.
    /// </summary>
    private sealed class Vp8lWorkspace {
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

        internal Vp8lWorkspace(int pixelCount) => _pixelCount = pixelCount;

        internal int[] ClearedHeads(int length) {
            if (_heads.Length < length) _heads = new int[1 << GetVp8lMatchHashBits(_pixelCount)];
            else Array.Clear(_heads, 0, length);
            return _heads;
        }

        internal int[] Previous(int length) {
            if (_previous.Length < length) _previous = new int[_pixelCount];
            return _previous;
        }

        internal ushort[] Lengths(int length) => Ensure(ref _lengths, length);

        internal int[] Distances(int length) => Ensure(ref _distances, length);

        internal double[] Costs(int length) => Ensure(ref _costs, length);

        internal ushort[] Steps(int length) => Ensure(ref _steps, length);

        internal void ReleasePrevious() => _previous = Array.Empty<int>();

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
            return tokens != null && tokens.Length >= capacity ? tokens : new ulong[capacity];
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

        private static T[] Ensure<T>(ref T[] buffer, int length) {
            if (buffer.Length < length) buffer = new T[length];
            return buffer;
        }
    }
}
