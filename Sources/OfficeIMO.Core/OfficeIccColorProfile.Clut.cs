namespace OfficeIMO.Drawing;

public sealed partial class OfficeIccColorProfile {
    /// <summary>A sampled colour table of up to eight inputs, interpolated between its grid points.</summary>
    private sealed class Clut {
        private static readonly double[] ByteValues = CreateByteValues();
        private readonly byte[] _payload;
        private readonly int[] _grid;
        private readonly int[] _strides;
        private readonly int _offset, _outputChannels, _precision;

        internal Clut(byte[] payload, int[] grid, int outputChannels, int precision, int offset = 0) {
            _payload = payload; _grid = grid; _outputChannels = outputChannels; _precision = precision; _offset = offset;
            _strides = new int[grid.Length];
            int stride = outputChannels * precision;
            for (int channel = grid.Length - 1; channel >= 0; channel--) {
                _strides[channel] = stride;
                stride *= grid[channel];
            }
        }

        internal long RetainedByteCount => checked(88L + _payload.LongLength + _grid.LongLength * 8L);

        internal void Interpolate(double input0, double input1, double input2, double input3,
            out double output0, out double output1, out double output2, out double output3) =>
            Interpolate(new DeviceComponentValues(_grid.Length, input0, input1, input2, input3),
                out output0, out output1, out output2, out output3);

        internal void Interpolate(DeviceComponentValues input,
            out double output0, out double output1, out double output2, out double output3) {
            Span<double> values = stackalloc double[8];
            input.CopyTo(values);
            // Every channel doubles the corners reached so far: the lower half stays, the upper half moves one grid step.
            Span<double> weights = stackalloc double[1 << _grid.Length];
            Span<int> offsets = stackalloc int[1 << _grid.Length];
            weights[0] = 1D;
            offsets[0] = _offset;
            int corners = 1;
            for (int channel = 0; channel < _grid.Length; channel++) {
                double position = Clamp01(values[channel]) * (_grid[channel] - 1);
                int lower = Math.Min((int)position, _grid[channel] - 2);
                double fraction = position - lower;
                int stride = _strides[channel];
                for (int corner = 0; corner < corners; corner++) {
                    double weight = weights[corner];
                    int offset = offsets[corner] + lower * stride;
                    weights[corner] = weight * (1D - fraction);
                    offsets[corner] = offset;
                    weights[corner + corners] = weight * fraction;
                    offsets[corner + corners] = offset + stride;
                }
                corners *= 2;
            }
            output0 = output1 = output2 = output3 = 0D;
            for (int corner = 0; corner < weights.Length; corner++) {
                double weight = weights[corner];
                if (weight == 0D) continue;
                int offset = offsets[corner];
                output0 += ReadNormalized(offset) * weight;
                output1 += ReadNormalized(offset + _precision) * weight;
                output2 += ReadNormalized(offset + 2 * _precision) * weight;
                if (_outputChannels == 4) output3 += ReadNormalized(offset + 3 * _precision) * weight;
            }
        }

        private double ReadNormalized(int offset) => _precision == 1
            ? ByteValues[_payload[offset]] : ReadUInt16(_payload, offset) / 65535D;

        private static double[] CreateByteValues() {
            var values = new double[256];
            for (int value = 0; value < values.Length; value++) values[value] = value / 255D;
            return values;
        }
    }
}
