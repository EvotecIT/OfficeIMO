namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Reverses the byte transforms of RAR 4. Delta ranges are laid out as in RAR 5 and use its transform.</summary>
internal static class RarLegacyFilters {
    private const int CancellationInterval = 65536;

    /// <summary>Turns absolute call targets back into relative ones. The position is the member offset of the first byte.</summary>
    internal static void ApplyX86(byte[] bytes, int length, long position, bool jumps, CancellationToken token) {
        const int span = 1 << 24;
        int nextCheck = 0;
        for (int index = 0; index + 5 <= length;) {
            if (index >= nextCheck) {
                token.ThrowIfCancellationRequested();
                nextCheck = index + CancellationInterval;
            }
            byte opcode = bytes[index++];
            if (opcode != 0xe8 && (!jumps || opcode != 0xe9)) continue;
            // Unlike RAR 5, the position does not wrap at 16 MiB.
            int operand = unchecked((int)(position + index));
            int address = bytes[index] | bytes[index + 1] << 8 | bytes[index + 2] << 16 | bytes[index + 3] << 24;
            if (address >= 0 ? address < span : unchecked(address + operand) >= 0) {
                address = unchecked(address >= 0 ? address - operand : address + span);
                bytes[index] = unchecked((byte)address);
                bytes[index + 1] = unchecked((byte)(address >> 8));
                bytes[index + 2] = unchecked((byte)(address >> 16));
                bytes[index + 3] = unchecked((byte)(address >> 24));
            }
            index += 4;
        }
    }

    /// <summary>Restores three-byte pixels. The stored row size is three more than the bytes of a row.</summary>
    internal static void ApplyRgb(byte[] raw, byte[] output, int length, int row, int phase, CancellationToken token) {
        int input = 0;
        for (int channel = 0; channel < 3; channel++) {
            int left = 0;
            for (int index = channel; index < length; index += 3) {
                if (input % CancellationInterval == 0) token.ThrowIfCancellationRequested();
                int predicted = left;
                if (index >= row) {
                    int up = output[index - row + 3], corner = output[index - row];
                    int estimate = left + up - corner;
                    int toLeft = Math.Abs(estimate - left), toUp = Math.Abs(estimate - up), toCorner = Math.Abs(estimate - corner);
                    if (toLeft > toUp || toLeft > toCorner) predicted = toUp <= toCorner ? up : corner;
                }
                left = (predicted - raw[input++]) & 255;
                output[index] = (byte)left;
            }
        }
        // The prediction above needs the values without this addition, so it can't be done in the same pass.
        for (int index = phase; index + 2 < length; index += 3) {
            byte middle = output[index + 1];
            output[index] = unchecked((byte)(output[index] + middle));
            output[index + 2] = unchecked((byte)(output[index + 2] + middle));
        }
    }

    /// <summary>Restores samples whose predictor adapts every 32 samples, separately for each channel.</summary>
    internal static void ApplyAudio(byte[] raw, byte[] output, int length, int channels, CancellationToken token) {
        var weights = new int[3];
        var errors = new int[7];
        int input = 0;
        for (int channel = 0; channel < channels; channel++) {
            Array.Clear(weights, 0, weights.Length);
            Array.Clear(errors, 0, errors.Length);
            int last = 0, change = 0, first = 0, second = 0, third;
            for (int index = channel, sample = 0; index < length; index += channels, sample++) {
                if (input % CancellationInterval == 0) token.ThrowIfCancellationRequested();
                third = second;
                second = change - first;
                first = change;
                int predicted = (8 * last + weights[0] * first + weights[1] * second + weights[2] * third) >> 3;
                byte stored = raw[input++];
                int value = (predicted - stored) & 255;
                output[index] = (byte)value;
                change = unchecked((sbyte)(value - last));
                last = value;

                int error = unchecked((sbyte)stored) * 8;
                errors[0] += Math.Abs(error);
                errors[1] += Math.Abs(error - first);
                errors[2] += Math.Abs(error + first);
                errors[3] += Math.Abs(error - second);
                errors[4] += Math.Abs(error + second);
                errors[5] += Math.Abs(error - third);
                errors[6] += Math.Abs(error + third);
                // The first sample adapts too.
                if (sample % 32 == 0) Adapt(weights, errors);
            }
        }
    }

    private static void Adapt(int[] weights, int[] errors) {
        int best = 0;
        for (int i = 1; i < errors.Length; i++) {
            if (errors[i] < errors[best]) best = i;
        }
        Array.Clear(errors, 0, errors.Length);
        if (best == 0) return;
        int weight = (best - 1) / 2;
        if (best % 2 == 0) {
            if (weights[weight] < 16) weights[weight]++;
        } else if (weights[weight] >= -16) {
            weights[weight]--;
        }
    }
}
