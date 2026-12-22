// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    /// <summary>Predicts a whole block into the plane, and leaves the prediction in <paramref name="predicted"/>.</summary>
    private void PredictIntoPlane(byte[] plane, int width, int height, int x, int y, int size, int mode, byte[] predicted) {
        OfficeVp8Prediction.PredictBlock(plane, width, height, x, y, size, mode, predicted, _scratch);
        for (int row = 0; row < size; row++) Buffer.BlockCopy(predicted, row * size, plane, (y + row) * width + x, size);
    }
}
