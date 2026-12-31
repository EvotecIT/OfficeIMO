namespace OfficeIMO.Drawing;

internal static partial class OfficeJpegWriter {
    // Baseline encoding consumes each MCU immediately when the coefficients are not kept.
    private static void EncodeBaselinePixels(
        Stream stream, int width, int height, byte[] rgba, int stride, int rowOffset, int rowStride,
        ComponentSpec[] components, int maxH, int maxV, int[] qY, int[] qC, HuffmanTableSet tables,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        var allComponents = new int[components.Length];
        for (int index = 0; index < allComponents.Length; index++) allComponents[index] = index;
        WriteSos(stream, components, allComponents, 0, 63, 0, 0);
        var writer = new BitWriter(stream);
        VisitBaselineBlocks(writer, null, width, height, rgba, stride, rowOffset, rowStride,
            components, maxH, maxV, qY, qC, tables, cancellationToken, checkpointObserver);
        writer.Flush();
    }

    // Transforms every block in scan order and writes its symbols, or only counts them when counts are given.
    private static void VisitBaselineBlocks(
        BitWriter? writer, SymbolCounts? counts, int width, int height, byte[] rgba, int stride, int rowOffset, int rowStride,
        ComponentSpec[] components, int maxH, int maxV, int[] qY, int[] qC, HuffmanTableSet tables,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        var luma = new int[64];
        var cb = new int[64];
        var cr = new int[64];
        var quantized = new int[64];
        var workspace = new double[64];
        int previousY = 0, previousCb = 0, previousCr = 0;
        int mcuWidth = maxH * 8;
        int mcuHeight = maxV * 8;
        int columns = (width + mcuWidth - 1) / mcuWidth;
        int rows = (height + mcuHeight - 1) / mcuHeight;
        ComponentSpec y = components[0];
        bool hasChroma = components.Length > 1, fourInks = components.Length == 4;
        int previousK = 0;
        for (int row = 0; row < rows; row++) {
            // The first row checkpoint runs before any output in WriteRgbaCore.
            if (row != 0) checkpointObserver?.Invoke(OfficeRasterEncodingCheckpoint.JpegCoefficientRow);
            cancellationToken.ThrowIfCancellationRequested();
            for (int column = 0; column < columns; column++) {
                for (int vertical = 0; vertical < y.V; vertical++) {
                    for (int horizontal = 0; horizontal < y.H; horizontal++) {
                        LoadBlockLuma(rgba, stride, rowOffset, rowStride, width, height,
                            column * mcuWidth + horizontal * 8, row * mcuHeight + vertical * 8, luma, opaque: fourInks);
                        if (counts != null) CountBlock(luma, qY, counts.DcLuma, counts.AcLuma, ref previousY, quantized, workspace);
                        else EncodeBlock(writer!, luma, qY, tables.DcLuma.Table, tables.AcLuma.Table,
                            ref previousY, quantized, workspace);
                    }
                }
                if (!hasChroma) continue;
                LoadBlockChroma(rgba, stride, rowOffset, rowStride, width, height,
                    column * mcuWidth, row * mcuHeight, maxH / components[1].H, maxV / components[1].V, cb, cr, opaque: fourInks);
                if (counts != null) {
                    CountBlock(cb, qC, counts.DcChroma, counts.AcChroma, ref previousCb, quantized, workspace);
                    CountBlock(cr, qC, counts.DcChroma, counts.AcChroma, ref previousCr, quantized, workspace);
                } else {
                    EncodeBlock(writer!, cb, qC, tables.DcChroma.Table, tables.AcChroma.Table,
                        ref previousCb, quantized, workspace);
                    EncodeBlock(writer!, cr, qC, tables.DcChroma.Table, tables.AcChroma.Table,
                        ref previousCr, quantized, workspace);
                }
                if (!fourInks) continue;
                for (int vertical = 0; vertical < y.V; vertical++) {
                    for (int horizontal = 0; horizontal < y.H; horizontal++) {
                        LoadBlockFourth(rgba, rowOffset, rowStride, width, height,
                            column * mcuWidth + horizontal * 8, row * mcuHeight + vertical * 8, luma);
                        if (counts != null) CountBlock(luma, qY, counts.DcLuma, counts.AcLuma, ref previousK, quantized, workspace);
                        else EncodeBlock(writer!, luma, qY, tables.DcLuma.Table, tables.AcLuma.Table, ref previousK, quantized, workspace);
                    }
                }
            }
        }
    }

    private static void CountBlock(int[] input, int[] quant, int[] dc, int[] ac, ref int previousDc, int[] quantized, double[] workspace) {
        OfficeJpegForwardTransform.Quantize(input, quant, quantized, workspace);
        dc[BitCount(quantized[0] - previousDc)]++;
        previousDc = quantized[0];
        int zeroRun = 0;
        for (int i = 1; i < 64; i++) {
            int value = quantized[ZigZag[i]];
            if (value == 0) {
                zeroRun++;
                continue;
            }
            for (; zeroRun >= 16; zeroRun -= 16) ac[0xF0]++;
            ac[(zeroRun << 4) | BitCount(value)]++;
            zeroRun = 0;
        }
        if (zeroRun > 0) ac[0x00]++;
    }
}
