namespace OfficeIMO.Drawing;

internal static partial class OfficeJpegReader {
    private struct Component {
        public byte Id;
        public int H;
        public int V;
        public byte QuantId;
        public byte DcTable;
        public byte AcTable;
    }

    private struct JpegFrame {
        public int Precision;
        public int Width;
        public int Height;
        public int ComponentCount;
        public Component[] Components;
        public int MaxH;
        public int MaxV;
    }

    private struct ScanHeader {
        public int[] ComponentIndices;
        public byte Ss;
        public byte Se;
        public byte Ah;
        public byte Al;
    }

    internal static bool TryInitializeDecodeWorkingSet(
        long retainedEncodedBytes,
        int width,
        int height,
        int orientation,
        out long reservedBytes,
        int outputComponents = 4, int outputSampleBytes = 1) {
        reservedBytes = 0L;
        if (retainedEncodedBytes < 0L || width < 1 || height < 1 || orientation < 1 || orientation > 8 || outputComponents < 1 || outputComponents > 255 || outputSampleBytes < 1 || outputSampleBytes > 2) {
            return false;
        }
        try {
            long rgbaBytes = checked((long)width * height * 4L);
            reservedBytes = checked(
                retainedEncodedBytes + checked((long)width * height * outputComponents * outputSampleBytes) +
                (orientation > 1 ? rgbaBytes : 0L) + 64L * 1024L);
            return reservedBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            reservedBytes = 0L;
            return false;
        }
    }

    internal static bool TryReserveOrientationCanvas(
        int width,
        int height,
        ref long reservedBytes,
        ref bool orientationCanvasReserved) {
        if (orientationCanvasReserved) return true;
        if (width < 1 || height < 1 || reservedBytes < 0L) return false;
        try {
            long rgbaBytes = checked((long)width * height * 4L);
            long updatedBytes = checked(reservedBytes + rgbaBytes);
            if (updatedBytes > OfficeRasterGuards.MaxDecodedBytes) return false;
            reservedBytes = updatedBytes;
            orientationCanvasReserved = true;
            return true;
        } catch (OverflowException) {
            return false;
        }
    }

    // Chooses how a rotated picture is turned before anything is allocated: with a second canvas
    // when that fits beside the working set, otherwise inside the RGBA buffer with one bit per pixel.
    private static bool TryReserveOutput(long retainedEncodedBytes, JpegFrame output, int orientation, long decodeBytes,
        int outputComponents, int outputSampleBytes, out long reservedBytes, out bool rotateInPlace) {
        rotateInPlace = false;
        // Huffman lookups are reserved later, while the scans are read.
        long needed = decodeBytes + 128L * 1024L;
        if (TryInitializeDecodeWorkingSet(retainedEncodedBytes, output.Width, output.Height, orientation, out reservedBytes,
                outputComponents, outputSampleBytes) &&
            (orientation == 1 || reservedBytes + needed <= OfficeRasterGuards.MaxDecodedBytes)) return true;
        if (orientation == 1 || !TryInitializeDecodeWorkingSet(retainedEncodedBytes, output.Width, output.Height, 1,
                out reservedBytes, outputComponents, outputSampleBytes)) return false;
        rotateInPlace = true;
        return TryReserveInPlaceRotation(output, ref reservedBytes);
    }

    private static bool TryReserveInPlaceRotation(JpegFrame output, ref long reservedBytes) {
        long updated = reservedBytes + ((long)output.Width * output.Height + 31L) / 32L * 4L;
        if (updated > OfficeRasterGuards.MaxDecodedBytes) return false;
        reservedBytes = updated;
        return true;
    }

    private static long GetSamplePlaneBytes(JpegFrame frame, int mcuCols, int mcuRows, int blockSize) {
        long bytes = 0L;
        for (int i = 0; i < frame.ComponentCount; i++) {
            Component component = frame.Components[i];
            // Each component also keeps one block of coefficients, samples and workspace.
            bytes += (long)mcuCols * component.H * mcuRows * component.V * blockSize * blockSize * (frame.Precision > 8 ? 2 : 1) + 1088L;
        }
        return bytes;
    }

    private sealed class BaselineState {
        public BaselineComponentState[] Components = Array.Empty<BaselineComponentState>();
        public bool[] DecodedComponents = Array.Empty<bool>();
        public int McuCols;
        public int McuRows;
        private long _reservedBytes;
        private bool _orientationCanvasReserved;
        public bool RotateInPlace { get; private set; }
        // Set when the picture is rendered while its only scan is read, see BaselineBands.
        public BaselineBands? Bands { get; private set; }
        // Set when the color components are written while the only scan is read.
        public BaselineComponentBands? ComponentBands { get; private set; }

        /// <summary>
        /// Prepares a picture whose complete sample planes do not fit next to its pixels. Its rows are rendered while the
        /// scan is read, so only three rows of blocks are kept. A picture that is reduced takes this way to have its colors
        /// converted before they are averaged.
        /// </summary>
        public static BaselineState? TryCreateBands(JpegFrame frame, ScanHeader scan, int orientation, long retainedEncodedBytes,
            int? adobeTransform, bool highQualityChroma, int reduction = 1, OfficeIccPixelConverter? colors = null) {
            if (frame.Precision != 8 || scan.ComponentIndices.Length != frame.ComponentCount) return null;
            // Blocks of a single component are stored one by one and not in groups.
            if (frame.ComponentCount == 1 && (frame.MaxH != 1 || frame.MaxV != 1)) return null;
            int mcuCols = (frame.Width + frame.MaxH * 8 - 1) / (frame.MaxH * 8);
            int mcuRows = (frame.Height + frame.MaxV * 8 - 1) / (frame.MaxV * 8);
            if (reduction == 1 && TryInitializeDecodeWorkingSet(retainedEncodedBytes, frame.Width, frame.Height, 1, out long complete) &&
                complete + GetSamplePlaneBytes(frame, mcuCols, mcuRows, 8) + 128L * 1024L <= OfficeRasterGuards.MaxDecodedBytes) return null;
            long bandBytes = 3L * GetSamplePlaneBytes(frame, mcuCols, 1, 8) + GetChromaAxisBytes(frame.Width, frame.Height);
            if (reduction > 1) bandBytes += frame.Width * 4L + OfficeReducedImageRows.GetWorkingBytes(frame.Width, reduction);
            if (!TryReserveOutput(retainedEncodedBytes, ReduceFrame(frame, reduction), orientation, bandBytes, 4, 1, out long aggregateBytes, out bool rotateInPlace) ||
                aggregateBytes + bandBytes > OfficeRasterGuards.MaxDecodedBytes) return null;
            OfficeReducedImageRows? reduced = reduction > 1 ? new OfficeReducedImageRows(frame.Width, frame.Height, reduction, colors) : null;
            if (!TryCreateBandPlan(frame, mcuRows, adobeTransform, highQualityChroma, output: null,
                    out BandPlan? plan, reduced, colors?.HasInks == true)) return null;
            aggregateBytes += bandBytes;
            var components = new BaselineComponentState[frame.ComponentCount];
            var rings = new BandRing[frame.ComponentCount];
            long ringBytes = 0L; // part of bandBytes
            for (int i = 0; i < components.Length; i++) {
                Component component = frame.Components[i];
                rings[i] = new BandRing(component, mcuCols * component.H, ref ringBytes);
                components[i] = rings[i].Samples;
            }
            return new BaselineState {
                Components = components,
                DecodedComponents = new bool[frame.ComponentCount],
                McuCols = mcuCols,
                McuRows = mcuRows,
                Bands = new BaselineBands(plan!, rings, mcuRows),
                RotateInPlace = rotateInPlace,
                _reservedBytes = aggregateBytes,
                _orientationCanvasReserved = orientation > 1
            };
        }

        /// <summary>
        /// Prepares a grayscale or three-component picture whose components are wanted without interpolation. Each row of blocks is
        /// written to the output once it is read, so only one is kept. Admits what <see cref="Create"/> admits.
        /// </summary>
        public static BaselineState? TryCreateComponentBands(JpegFrame frame, ScanHeader scan, int orientation, long retainedEncodedBytes,
            bool transformYccToRgb) {
            if (frame.Precision != 8 || frame.ComponentCount is not (1 or 3) || scan.ComponentIndices.Length != frame.ComponentCount ||
                frame.ComponentCount == 1 && (frame.MaxH != 1 || frame.MaxV != 1)) return null;
            int mcuCols = (frame.Width + frame.MaxH * 8 - 1) / (frame.MaxH * 8);
            int mcuRows = (frame.Height + frame.MaxV * 8 - 1) / (frame.MaxV * 8);
            long planeBytes = GetSamplePlaneBytes(frame, mcuCols, mcuRows, 8);
            if (!TryReserveOutput(retainedEncodedBytes, frame, orientation, planeBytes, 4, 1, out long aggregateBytes, out bool rotateInPlace) ||
                aggregateBytes + planeBytes > OfficeRasterGuards.MaxDecodedBytes) return null;
            var components = new BaselineComponentState[frame.ComponentCount];
            long bandBytes = 0L; // part of planeBytes
            for (int i = 0; i < components.Length; i++) {
                Component component = frame.Components[i];
                components[i] = new BaselineComponentState(component, mcuCols * component.H, component.V, ref bandBytes);
            }
            return new BaselineState {
                Components = components,
                DecodedComponents = new bool[frame.ComponentCount],
                McuCols = mcuCols,
                McuRows = mcuRows,
                ComponentBands = new BaselineComponentBands(frame, components, transformYccToRgb),
                RotateInPlace = rotateInPlace,
                _reservedBytes = aggregateBytes + planeBytes,
                _orientationCanvasReserved = orientation > 1
            };
        }

        public static BaselineState Create(JpegFrame frame, int orientation, long retainedEncodedBytes, bool preserveRaw16 = false,
            int reduction = 1) {
            JpegFrame output = ReduceFrame(frame, reduction);
            var mcuWidth = frame.MaxH * 8;
            var mcuHeight = frame.MaxV * 8;
            var mcuCols = (frame.Width + mcuWidth - 1) / mcuWidth;
            var mcuRows = (frame.Height + mcuHeight - 1) / mcuHeight;
            var components = new BaselineComponentState[frame.ComponentCount];
            if (!TryReserveOutput(retainedEncodedBytes, output, orientation, GetSamplePlaneBytes(frame, mcuCols, mcuRows, 8 / reduction),
                    Math.Max(4, frame.ComponentCount), preserveRaw16 ? 2 : 1, out long aggregateBytes, out bool rotateInPlace)) {
                throw new FormatException(JpegDimensionsLimitMessage);
            }
            for (var i = 0; i < frame.ComponentCount; i++) {
                var component = frame.Components[i];
                var blocksPerRow = OfficeRasterGuards.EnsureByteCount((long)mcuCols * component.H, JpegDimensionsLimitMessage);
                var blocksPerCol = OfficeRasterGuards.EnsureByteCount((long)mcuRows * component.V, JpegDimensionsLimitMessage);
                components[i] = new BaselineComponentState(component, blocksPerRow, blocksPerCol, ref aggregateBytes, frame.Precision,
                    blockSize: 8 / reduction);
            }

            return new BaselineState {
                Components = components,
                DecodedComponents = new bool[frame.ComponentCount],
                McuCols = mcuCols,
                McuRows = mcuRows,
                RotateInPlace = rotateInPlace,
                _reservedBytes = aggregateBytes,
                _orientationCanvasReserved = orientation > 1
            };
        }

        public void PrepareAcLookup(ref HuffmanTable table) =>
            table.PrepareBaselineAcLookup(ref _reservedBytes);

        // Decode budget not yet reserved, for optional rendering tables.
        public long AvailableBytes => OfficeRasterGuards.MaxDecodedBytes - _reservedBytes;

        public void ReserveOrientationCanvas(JpegFrame frame) {
            if (TryReserveOrientationCanvas(
                    frame.Width, frame.Height, ref _reservedBytes, ref _orientationCanvasReserved)) return;
            if (!TryReserveInPlaceRotation(frame, ref _reservedBytes)) throw new FormatException(JpegDimensionsLimitMessage);
            RotateInPlace = _orientationCanvasReserved = true;
        }

        public byte[] RenderRgba(
            JpegFrame frame,
            int? adobeTransform,
            bool highQualityChroma,
            CancellationToken cancellationToken) {
            if (Bands != null) return Bands.Output;
            for (var i = 0; i < DecodedComponents.Length; i++) {
                if (!DecodedComponents[i]) throw new FormatException("Missing JPEG component scan.");
            }

            return ComposeRgba(frame, Components, adobeTransform, highQualityChroma, AvailableBytes, cancellationToken);
        }

        public byte[] RenderColorComponents(
            JpegFrame frame,
            int? adobeTransform,
            int? requestedColorTransform,
            bool usePdfColorTransformDefault,
            bool highQualityChroma,
            CancellationToken cancellationToken,
            out int componentCount) {
            for (var i = 0; i < DecodedComponents.Length; i++) {
                if (!DecodedComponents[i]) throw new FormatException("Missing JPEG component scan.");
            }

            if (ComponentBands != null) {
                componentCount = frame.ComponentCount;
                return ComponentBands.Output;
            }
            return ComposeColorComponents(
                frame,
                Components,
                adobeTransform,
                requestedColorTransform,
                usePdfColorTransformDefault,
                highQualityChroma,
                outputRgba: false,
                AvailableBytes,
                cancellationToken,
                out componentCount);
        }
    }

    private sealed class BaselineComponentState {
        public Component Component;
        public byte[] Buffer;
        public ushort[]? WideBuffer;
        public int SampleCount => WideBuffer?.Length ?? Buffer.Length;
        public int ReadSample(int index) => WideBuffer == null ? Buffer[index] : WideBuffer[index];
        public void WriteSample(int index, int value) {
            if (WideBuffer == null) Buffer[index] = (byte)value; else WideBuffer[index] = (ushort)value;
        }
        public void CopySamples(int from, int to, int count) {
            if (WideBuffer == null) Array.Copy(Buffer, from, Buffer, to, count);
            else Array.Copy(WideBuffer, from, WideBuffer, to, count);
        }
        public int[] BlockCoeffs;
        public byte[] BlockPixels;
        public int[] BlockWorkspace;
        public int Stride;
        /// <summary>Samples each block keeps along an axis: 8, or fewer when the image is decoded at a reduced size.</summary>
        public readonly int BlockSize;
        public int BlocksPerRow;
        public int BlocksPerCol;
        public int PrevDc;
        public int SampleMaximum = 255;
        public double[] WideWorkspace;

        private readonly int _planeLength;

        // Progressive decoding reserves the plane with the rest of its working set but
        // allocates it only when the image is rendered through component planes.
        public BaselineComponentState(Component component, int blocksPerRow, int blocksPerCol, ref long aggregateBytes, int precision = 8,
            bool allocatePlane = true, int blockSize = 8) {
            BlockSize = blockSize;
            Component = component;
            BlocksPerRow = blocksPerRow;
            BlocksPerCol = blocksPerCol;
            Stride = OfficeRasterGuards.EnsureByteCount((long)blocksPerRow * blockSize, JpegDimensionsLimitMessage);
            SampleMaximum = (1 << precision) - 1;
            int sampleBytes = precision > 8 ? 2 : 1;
            _planeLength = OfficeRasterGuards.EnsureByteArrayLength((long)Stride * blocksPerCol * blockSize * sampleBytes, ref aggregateBytes, JpegDimensionsLimitMessage);
            Buffer = Array.Empty<byte>();
            if (allocatePlane) AllocatePlane();
            BlockCoeffs = new int[OfficeRasterGuards.EnsureInt32ArrayLength(64, ref aggregateBytes, JpegDimensionsLimitMessage)];
            BlockPixels = new byte[OfficeRasterGuards.EnsureByteArrayLength(64, ref aggregateBytes, JpegDimensionsLimitMessage)];
            BlockWorkspace = new int[OfficeRasterGuards.EnsureInt32ArrayLength(64, ref aggregateBytes, JpegDimensionsLimitMessage)];
            WideWorkspace = precision == 12
                ? new double[OfficeRasterGuards.EnsureByteArrayLength(64 * sizeof(double), ref aggregateBytes, JpegDimensionsLimitMessage) / sizeof(double)]
                : Array.Empty<double>();
            PrevDc = 0;
        }

        public void AllocatePlane() {
            if (Buffer.Length != 0 || WideBuffer != null) return;
            if (SampleMaximum > 255) WideBuffer = new ushort[_planeLength / 2];
            else Buffer = new byte[_planeLength];
        }
    }

    private sealed class ProgressiveState {
        public ProgressiveComponentState[] Components = Array.Empty<ProgressiveComponentState>();
        public int McuCols;
        public int McuRows;
        private long _reservedBytes;
        private bool _orientationCanvasReserved;
        public bool RotateInPlace { get; private set; }
        // The RGBA output while it still holds the coefficients of a picture that has no room for both, see CoefficientStore.
        private byte[]? _sharedOutput;
        public bool SharesOutput => _sharedOutput != null;
        // RGBA rendered alongside the final scan, when the banded render overlapped it.
        public byte[]? RenderedRgba;

        public static ProgressiveState Create(
            JpegFrame frame,
            int[][] quantTables,
            int orientation,
            long retainedEncodedBytes, bool arithmeticCoding = false, bool allowSharedOutput = false) {
            // Arithmetic scans may define quantization tables late and never use the
            // Huffman refinement masks.
            var maxH = frame.MaxH;
            var maxV = frame.MaxV;
            var mcuWidth = maxH * 8;
            var mcuHeight = maxV * 8;
            var mcuCols = (frame.Width + mcuWidth - 1) / mcuWidth;
            var mcuRows = (frame.Height + mcuHeight - 1) / mcuHeight;

            var components = new ProgressiveComponentState[frame.ComponentCount];
            long planeBytes = GetSamplePlaneBytes(frame, mcuCols, mcuRows, 8);
            long samples = planeBytes / (frame.Precision > 8 ? 2 : 1);
            long decodeBytes = planeBytes + samples * sizeof(short) + (arithmeticCoding ? 0L : samples / 8L);
            if (allowSharedOutput && frame.Precision == 8 &&
                !(TryInitializeDecodeWorkingSet(retainedEncodedBytes, frame.Width, frame.Height, 1, out long complete) &&
                  complete + decodeBytes + 128L * 1024L <= OfficeRasterGuards.MaxDecodedBytes)) {
                return CreateShared(frame, quantTables, orientation, retainedEncodedBytes, mcuCols, mcuRows);
            }
            if (!TryReserveOutput(retainedEncodedBytes, frame, orientation, decodeBytes, Math.Max(4, frame.ComponentCount), 1,
                    out long aggregateBytes, out bool rotateInPlace)) {
                throw new FormatException(JpegDimensionsLimitMessage);
            }
            try {
                for (var i = 0; i < frame.ComponentCount; i++) {
                    var comp = frame.Components[i];
                    if (comp.QuantId >= quantTables.Length || !arithmeticCoding && quantTables[comp.QuantId] is null) {
                        throw new FormatException("Missing JPEG quantization table.");
                    }
                    var blocksPerRow = OfficeRasterGuards.EnsureByteCount((long)mcuCols * comp.H, JpegDimensionsLimitMessage);
                    var blocksPerCol = OfficeRasterGuards.EnsureByteCount((long)mcuRows * comp.V, JpegDimensionsLimitMessage);
                    components[i] = new ProgressiveComponentState(
                        comp,
                        blocksPerRow,
                        blocksPerCol,
                        quantTables[comp.QuantId] ?? Array.Empty<int>(),
                        ref aggregateBytes, frame.Precision, trackNonzeroPositions: !arithmeticCoding);
                }
                // Exact storage for every component is reserved above; pool rounding may use
                // only what is left after room for a later orientation canvas and lookups.
                long headroom = (orientation > 1 ? 0L : (long)frame.Width * frame.Height * 4L) + 64L * 1024L;
                foreach (ProgressiveComponentState component in components) component.AllocateBuffers(ref aggregateBytes, headroom);
            } catch {
                foreach (ProgressiveComponentState? created in components) created?.ReturnBuffers();
                throw;
            }

            return new ProgressiveState {
                Components = components,
                McuCols = mcuCols,
                McuRows = mcuRows,
                RotateInPlace = rotateInPlace,
                _reservedBytes = aggregateBytes,
                _orientationCanvasReserved = orientation > 1
            };
        }

        // The coefficients of the largest pictures do not fit next to their pixels, but they do fit
        // inside the RGBA buffer: they are kept at its end, one band after another, and are read
        // from there before the rows rendered from the start of the buffer reach them.
        private static ProgressiveState CreateShared(JpegFrame frame, int[][] quantTables, int orientation,
            long retainedEncodedBytes, int mcuCols, int mcuRows) {
            long bandSamples = 0L;
            foreach (Component component in frame.Components) bandSamples += (long)mcuCols * component.H * component.V * 64L;
            long bandBytes = bandSamples * sizeof(short);
            long outputBytes = (long)frame.Width * frame.Height * 4L;
            long rowBytes = (long)frame.Width * frame.MaxV * 8L * 4L;
            long tail = outputBytes - bandBytes * mcuRows;
            // Band b is written once bands up to b + 1 are read. The distance to band b + 2 changes
            // evenly with b, so the first and the last case cover all of them.
            bool fits = frame.ComponentCount is 1 or 3 && tail >= 0L &&
                (mcuRows < 3 || rowBytes <= tail + 2L * bandBytes && (mcuRows - 2L) * rowBytes <= tail + (mcuRows - 1L) * bandBytes);
            // One band of coefficients, three of samples, and the masks of the whole picture.
            long decodeBytes = bandBytes + bandSamples / 8L + 3L * GetSamplePlaneBytes(frame, mcuCols, 1, 8) +
                bandSamples * mcuRows / 8L + GetChromaAxisBytes(frame.Width, frame.Height);
            if (!fits || !TryReserveOutput(retainedEncodedBytes, frame, orientation, decodeBytes, 4, 1,
                    out long aggregateBytes, out bool rotateInPlace) ||
                aggregateBytes + decodeBytes > OfficeRasterGuards.MaxDecodedBytes) {
                throw new FormatException(JpegDimensionsLimitMessage);
            }
            var output = OfficeRasterGuards.AllocateRgba32(frame.Width, frame.Height, JpegDimensionsLimitMessage);
            var components = new ProgressiveComponentState[frame.ComponentCount];
            long offset = tail;
            for (int i = 0; i < components.Length; i++) {
                Component component = frame.Components[i];
                if (component.QuantId >= quantTables.Length || quantTables[component.QuantId] is null) {
                    throw new FormatException("Missing JPEG quantization table.");
                }
                components[i] = new ProgressiveComponentState(component, mcuCols * component.H, mcuRows * component.V,
                    quantTables[component.QuantId], new CoefficientStore(output, offset, bandBytes, mcuCols * component.H * component.V, mcuRows));
                offset += (long)mcuCols * component.H * component.V * 64L * sizeof(short);
            }
            return new ProgressiveState {
                Components = components,
                McuCols = mcuCols,
                McuRows = mcuRows,
                RotateInPlace = rotateInPlace,
                _sharedOutput = output,
                _reservedBytes = aggregateBytes + decodeBytes,
                _orientationCanvasReserved = orientation > 1
            };
        }

        // Makes the coefficients of a scan row available when they are kept in the output.
        public void OpenRow(ScanHeader scan, int row) {
            if (_sharedOutput == null) return;
            foreach (int index in scan.ComponentIndices) {
                ProgressiveComponentState component = Components[index];
                component.OpenBand(scan.ComponentIndices.Length == 1 ? row / component.Component.V : row);
            }
        }

        public void CloseRows() {
            foreach (ProgressiveComponentState component in Components) component.CloseBand();
        }

        public void PrepareAcLookup(ref HuffmanTable table) =>
            table.PrepareBaselineAcLookup(ref _reservedBytes);

        // Decode budget not yet reserved, for optional rendering tables.
        public long AvailableBytes => OfficeRasterGuards.MaxDecodedBytes - _reservedBytes;

        public void ReserveOrientationCanvas(JpegFrame frame) {
            if (TryReserveOrientationCanvas(
                    frame.Width, frame.Height, ref _reservedBytes, ref _orientationCanvasReserved)) return;
            if (!TryReserveInPlaceRotation(frame, ref _reservedBytes)) throw new FormatException(JpegDimensionsLimitMessage);
            RotateInPlace = _orientationCanvasReserved = true;
        }

        // The decoder calls this once the image is rendered or decoding failed.
        public void ReturnBuffers() {
            foreach (ProgressiveComponentState component in Components) component.ReturnBuffers();
        }

        public byte[] RenderRgba(
            JpegFrame frame,
            int? adobeTransform,
            bool highQualityChroma,
            CancellationToken cancellationToken) {
            if (_sharedOutput != null) {
                foreach (ProgressiveComponentState component in Components) {
                    if (!HasBoundedQuantization(component.Quantization)) throw new FormatException(JpegDimensionsLimitMessage);
                }
                if (!TryCreateBandPlan(frame, McuRows, adobeTransform, highQualityChroma, _sharedOutput, out BandPlan? plan)) {
                    throw new FormatException(JpegDimensionsLimitMessage);
                }
                plan!.RenderBands(0, McuRows, CreateBandRings(this), cancellationToken);
                return _sharedOutput;
            }
            if (highQualityChroma && RenderedRgba != null) return RenderedRgba;
            if (highQualityChroma && TryRenderYccHighQualityBands(frame, this, adobeTransform, cancellationToken, out byte[] banded)) {
                return banded;
            }
            BaselineComponentState[] baselineStates = CreateBaselineStates(cancellationToken);
            return ComposeRgba(frame, baselineStates, adobeTransform, highQualityChroma, AvailableBytes, cancellationToken);
        }

        public byte[] RenderColorComponents(
            JpegFrame frame,
            int? adobeTransform,
            int? requestedColorTransform,
            bool usePdfColorTransformDefault,
            bool highQualityChroma,
            CancellationToken cancellationToken,
            out int componentCount) {
            BaselineComponentState[] baselineStates = CreateBaselineStates(cancellationToken);
            return ComposeColorComponents(
                frame,
                baselineStates,
                adobeTransform,
                requestedColorTransform,
                usePdfColorTransformDefault,
                highQualityChroma,
                outputRgba: false,
                AvailableBytes,
                cancellationToken,
                out componentCount);
        }

        private BaselineComponentState[] CreateBaselineStates(CancellationToken cancellationToken) {
            for (var i = 0; i < Components.Length; i++) {
                var compState = Components[i];
                var samples = compState.Samples;
                samples.AllocatePlane();
                // Sixteen-bit coefficients times quantizers in [0, 65535] cannot overflow Int32.
                bool boundedQuantization = HasBoundedQuantization(compState.Quantization);
                for (var by = 0; by < compState.BlocksPerCol; by++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    for (var bx = 0; bx < compState.BlocksPerRow; bx++) {
                        var baseIndex = (by * compState.BlocksPerRow + bx) * 64;
                        if (boundedQuantization) {
                            Dequantize(compState.Coeffs, baseIndex, compState.Quantization, samples.BlockCoeffs);
                        } else {
                            for (int coefficient = 0; coefficient < 64; coefficient++) {
                                samples.BlockCoeffs[coefficient] =
                                    checked(compState.Coeffs[baseIndex + coefficient] * compState.Quantization[coefficient]);
                            }
                        }
                        WriteDctBlock(samples, bx, by);
                    }
                }
            }

            var baselineStates = new BaselineComponentState[Components.Length];
            for (var i = 0; i < Components.Length; i++) {
                var compState = Components[i];
                baselineStates[i] = compState.Samples;
            }

            return baselineStates;
        }
    }

    private sealed class ProgressiveComponentState {
        public Component Component;
        public int BlocksPerRow;
        public int BlocksPerCol;
        public short[] Coeffs;
        // Per block, bit j set when the coefficient at zigzag position j is nonzero;
        // maintained by the Huffman AC scans for refinement.
        public ulong[] NonzeroPositions;
        public int[] Quantization;
        public BaselineComponentState Samples;
        public int PrevDc;

        public ProgressiveComponentState(
            Component component,
            int blocksPerRow,
            int blocksPerCol,
            int[] quantization,
            ref long aggregateBytes, int precision, bool trackNonzeroPositions) {
            Component = component;
            BlocksPerRow = blocksPerRow;
            BlocksPerCol = blocksPerCol;
            Quantization = quantization;
            var coeffLength = OfficeRasterGuards.EnsureInt16ArrayLength((long)BlocksPerRow * BlocksPerCol * 64, ref aggregateBytes, JpegDimensionsLimitMessage);
            int maskLength = trackNonzeroPositions
                ? OfficeRasterGuards.EnsureByteArrayLength(coeffLength / 64 * 8L, ref aggregateBytes, JpegDimensionsLimitMessage) / 8
                : 0;
            Samples = new BaselineComponentState(component, blocksPerRow, blocksPerCol, ref aggregateBytes, precision, allocatePlane: false);
            _coefficientLength = coeffLength;
            _maskLength = maskLength;
            Coeffs = Array.Empty<short>();
            NonzeroPositions = Array.Empty<ulong>();
            PrevDc = 0;
        }

        // Coefficients of one band at a time, copied from and to the store.
        public ProgressiveComponentState(Component component, int blocksPerRow, int blocksPerCol, int[] quantization, CoefficientStore store) {
            Component = component;
            BlocksPerRow = blocksPerRow;
            BlocksPerCol = blocksPerCol;
            Quantization = quantization;
            long reserved = 0L; // the caller reserves the band buffers
            Samples = new BaselineComponentState(component, blocksPerRow, component.V, ref reserved, allocatePlane: false);
            Coeffs = new short[blocksPerRow * component.V * 64];
            NonzeroPositions = new ulong[blocksPerRow * component.V];
            _store = store;
        }

        private readonly CoefficientStore? _store;
        private int _openBand = -1;
        private int _firstBlockRow;

        // Position of a block's first coefficient in Coeffs.
        public int GetBlockOffset(int blockX, int blockY) => ((blockY - _firstBlockRow) * BlocksPerRow + blockX) * 64;

        public void OpenBand(int band) {
            if (_store == null || band == _openBand) return;
            CloseBand();
            ReadBand(band);
            _openBand = band;
        }

        public void CloseBand() {
            if (_store == null || _openBand < 0) return;
            _store.Write(_openBand, Coeffs, NonzeroPositions);
            _openBand = -1;
        }

        // Rendering reads bands without writing them back, since its output replaces them.
        public void ReadBand(int band) {
            if (_store == null) return;
            _store.Read(band, Coeffs, NonzeroPositions);
            _firstBlockRow = band * Component.V;
        }

        private readonly int _coefficientLength;
        private readonly int _maskLength;

        // Called once every component's exact storage is reserved.
        public void AllocateBuffers(ref long aggregateBytes, long headroom) {
            Coeffs = RentCleared<short>(_coefficientLength, sizeof(short), ref aggregateBytes, headroom);
            NonzeroPositions = RentCleared<ulong>(_maskLength, sizeof(ulong), ref aggregateBytes, headroom);
        }

        // Coefficient planes are as large as the image and needed only while one image
        // decodes, so they come from the shared pool. The pool rounds lengths up to a power
        // of two; that extra capacity is charged to the decode budget, and a plane whose
        // rounding does not fit (keeping headroom free) is allocated at its exact length
        // instead. Only the requested length is cleared and used.
        private static T[] RentCleared<T>(int length, int elementSize, ref long aggregateBytes, long headroom) {
            if (length == 0) return Array.Empty<T>();
#if NET8_0_OR_GREATER
            if (length <= 1 << 30) {
                long capacity = Math.Max(16L, (long)System.Numerics.BitOperations.RoundUpToPowerOf2((uint)length));
                long rounded = checked(aggregateBytes + (capacity - length) * elementSize);
                if (rounded + headroom <= OfficeRasterGuards.MaxDecodedBytes) {
                    T[] array = System.Buffers.ArrayPool<T>.Shared.Rent(length);
                    if (array.Length <= capacity) {
                        aggregateBytes = rounded;
                        Array.Clear(array, 0, length);
                        return array;
                    }
                    System.Buffers.ArrayPool<T>.Shared.Return(array);
                }
            }
#endif
            return new T[length];
        }

        public void ReturnBuffers() {
#if NET8_0_OR_GREATER
            // Exact-length fallbacks are left to the collector.
            if (IsPooledLength(Coeffs.Length)) System.Buffers.ArrayPool<short>.Shared.Return(Coeffs);
            if (IsPooledLength(NonzeroPositions.Length)) System.Buffers.ArrayPool<ulong>.Shared.Return(NonzeroPositions);
#endif
            Coeffs = Array.Empty<short>();
            NonzeroPositions = Array.Empty<ulong>();
        }

        private static bool IsPooledLength(int length) => length >= 16 && (length & (length - 1)) == 0;
    }

    // The coefficients of one component inside the RGBA output, with the bands of all components interleaved.
    private sealed class CoefficientStore {
        private readonly byte[] _output;
        private readonly long _offset;
        private readonly long _bandBytes;
        private readonly int _blocksPerBand;
        private readonly ulong[] _masks;

        public CoefficientStore(byte[] output, long offset, long bandBytes, int blocksPerBand, int bands) {
            _output = output;
            _offset = offset;
            _bandBytes = bandBytes;
            _blocksPerBand = blocksPerBand;
            _masks = new ulong[checked(blocksPerBand * bands)];
        }

        private Span<byte> GetBand(int band) =>
            _output.AsSpan(checked((int)(_offset + band * _bandBytes)), _blocksPerBand * 64 * sizeof(short));

        public void Read(int band, short[] coefficients, ulong[] masks) {
            GetBand(band).CopyTo(System.Runtime.InteropServices.MemoryMarshal.AsBytes(coefficients.AsSpan()));
            Array.Copy(_masks, band * _blocksPerBand, masks, 0, _blocksPerBand);
        }

        public void Write(int band, short[] coefficients, ulong[] masks) {
            System.Runtime.InteropServices.MemoryMarshal.AsBytes(coefficients.AsSpan()).CopyTo(GetBand(band));
            Array.Copy(masks, 0, _masks, band * _blocksPerBand, _blocksPerBand);
        }
    }

}
