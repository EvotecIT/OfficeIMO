// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    /// <summary>Writes one block of quantized coefficients and returns whether any of them is not zero.</summary>
    private static bool EncodeBlockCoefficients(OfficeVp8BoolEncoder encoder, int[] probabilities, int blockType, int context,
        int[] coefficients, int offset) {
        int first = blockType == OfficeVp8Tables.LumaAc ? 1 : 0;
        int last = CoefficientsPerBlock - 1;
        while (last >= first && coefficients[offset + ZigZagToNaturalOrder[last]] == 0) last--;

        bool previousWasZero = false;
        for (int index = first; index < CoefficientsPerBlock; index++) {
            int node = ((blockType * CoeffBands + CoeffBandTable[index]) * CoeffPrevContexts + context) * CoeffEntropyNodes;
            if (index > last) {
                // The last coefficient written was not zero, so the end can be signalled.
                encoder.WriteBool(probabilities[node], false);
                break;
            }
            // A zero is never followed by the end of the block, so its successor leaves that choice out.
            if (!previousWasZero) encoder.WriteBool(probabilities[node], true);
            int value = coefficients[offset + ZigZagToNaturalOrder[index]];
            previousWasZero = value == 0;
            encoder.WriteBool(probabilities[node + 1], !previousWasZero);
            if (previousWasZero) {
                context = 0;
                continue;
            }
            int magnitude = Math.Abs(value);
            encoder.WriteBool(probabilities[node + 2], magnitude > 1);
            if (magnitude > 1) WriteCoefficientMagnitude(encoder, probabilities, node, magnitude);
            encoder.WriteBool(128, value < 0);
            context = magnitude > 1 ? 2 : 1;
        }
        return last >= first;
    }

    // Two to four have codes of their own; larger magnitudes name a range and the offset inside it.
    private static void WriteCoefficientMagnitude(OfficeVp8BoolEncoder encoder, int[] probabilities, int node, int magnitude) {
        encoder.WriteBool(probabilities[node + 3], magnitude > 4);
        if (magnitude <= 4) {
            encoder.WriteBool(probabilities[node + 4], magnitude > 2);
            if (magnitude > 2) encoder.WriteBool(probabilities[node + 5], magnitude == 4);
            return;
        }
        int category = 0;
        while (category < CoeffCategoryBase.Length - 1 && magnitude >= CoeffCategoryBase[category + 1]) category++;
        encoder.WriteBool(probabilities[node + 6], category >= 2);
        if (category < 2) {
            encoder.WriteBool(probabilities[node + 7], category == 1);
        } else {
            encoder.WriteBool(probabilities[node + 8], category >= 4);
            encoder.WriteBool(probabilities[node + (category < 4 ? 9 : 10)], (category & 1) != 0);
        }
        byte[] extraProbabilities = OfficeVp8Tables.CoefficientCategoryProbabilities[category];
        int extra = magnitude - CoeffCategoryBase[category];
        for (int bit = 0; bit < extraProbabilities.Length; bit++) {
            encoder.WriteBool(extraProbabilities[bit], ((extra >> (extraProbabilities.Length - bit - 1)) & 1) != 0);
        }
    }
}
