namespace OfficeIMO.Drawing;

internal static partial class OfficeJpegReader {
    // Progressive eight-bit YCbCr with high-quality chroma renders one MCU row (band) at
    // a time: each band's blocks are dequantized and transformed into small rotating
    // buffers and converted straight into the RGBA output, so no full-frame component
    // planes are allocated. Chroma interpolation reads at most one row from each
    // neighboring band, which stays resident in the three-band ring. Pixels are the
    // ones ComposeColorComponents produces from complete planes.
    private static bool TryRenderYccHighQualityBands(
        JpegFrame frame,
        ProgressiveState state,
        int? adobeTransform,
        CancellationToken cancellationToken,
        out byte[] rgba) {
        rgba = Array.Empty<byte>();
        if (!TryCreateBandPlan(frame, state, adobeTransform, out BandPlan? plan, out int workers) || plan == null) return false;
        int bands = state.McuRows;
        if (workers <= 1) {
            plan.RenderBands(0, bands, CreateBandRings(state), cancellationToken);
        } else {
            Parallel.For(0, workers, new ParallelOptions {
                CancellationToken = cancellationToken,
                MaxDegreeOfParallelism = workers
            }, worker => plan.RenderBands(
                (int)((long)bands * worker / workers),
                (int)((long)bands * (worker + 1) / workers),
                CreateBandRings(state),
                cancellationToken));
        }
        rgba = plan.Output;
        return true;
    }

    private static int GetBandWorkers(JpegFrame frame, int bands) =>
        (long)frame.Width * frame.Height >= 262_144 && frame.Height >= 16 && Environment.ProcessorCount > 1
            ? Math.Min(Math.Min(8, Environment.ProcessorCount), bands)
            : 1;

    private static bool TryCreateBandPlan(
        JpegFrame frame,
        ProgressiveState state,
        int? adobeTransform,
        out BandPlan? plan,
        out int workers) {
        plan = null;
        workers = 1;
        if (frame.Precision != 8 || frame.ComponentCount != 3 || state.Components.Length != 3) return false;
        int bands = state.McuRows;
        workers = GetBandWorkers(frame, bands);
        // Band rings and axis tables replace the component planes the state reserved but
        // never allocated; together they must fit that reservation plus the unreserved budget.
        long planeBytes = 0L;
        long bandBytes = 0L;
        foreach (ProgressiveComponentState component in state.Components) {
            long componentBandBytes = (long)component.Samples.Stride * component.Component.V * 8L;
            planeBytes += componentBandBytes * component.BlocksPerCol / component.Component.V;
            bandBytes += 3L * (componentBandBytes + 24L + 4L * 64L * 3L);
        }
        if (workers * bandBytes + GetChromaAxisBytes(frame.Width, frame.Height) > planeBytes + state.AvailableBytes) {
            return false;
        }

        // Bounded tables keep dequantization exception-free inside the parallel bands.
        foreach (ProgressiveComponentState component in state.Components) {
            if (!HasBoundedQuantization(component.Quantization)) return false;
        }
        return TryCreateBandPlan(frame, bands, adobeTransform, highQualityChroma: true, output: null, out plan);
    }

    // Eight-bit YCbCr and grayscale pictures can be rendered by bands. The output is allocated unless one is given. The rows of a reduced picture, which can also be plain
    // RGB or the inks of a CMYK picture, are averaged one by one instead of written to an output.
    private static bool TryCreateBandPlan(JpegFrame frame, int mcuRows, int? adobeTransform, bool highQualityChroma,
        byte[]? output, out BandPlan? plan, OfficeReducedImageRows? reduced = null, bool inks = false) {
        plan = null;
        if (frame.Precision != 8 || !(frame.ComponentCount == 4 ? inks : !inks && frame.ComponentCount is 1 or 3)) return false;
        var components = frame.Components;
        int luma = 0, cb = -1, cr = -1, black = -1;
        bool converts = frame.ComponentCount == 3;
        ChromaAxis? cbColumns = null, crColumns = null, cbRows = null, crRows = null;
        if (frame.ComponentCount == 4) {
            converts = adobeTransform == 2;
            FindInkComponents(frame, converts, out luma, out cb, out cr, out black);
        } else if (frame.ComponentCount == 3) {
            int red = FindComponentIndex(components, 'R'), green = FindComponentIndex(components, 'G'), blue = FindComponentIndex(components, 'B');
            bool hasRgbComponentIds = red >= 0 && green >= 0 && blue >= 0;
            converts = adobeTransform.HasValue ? adobeTransform.Value == 1 : !hasRgbComponentIds;
            if (!converts && reduced == null) return false;
            luma = FindComponentIndex(components, 1);
            cb = FindComponentIndex(components, 2);
            cr = FindComponentIndex(components, 3);
            if (luma < 0 || cb < 0 || cr < 0) {
                luma = 0;
                cb = 1;
                cr = 2;
            }
            if (!converts) (luma, cb, cr) = hasRgbComponentIds ? (red, green, blue) : (0, 1, 2);
        }
        if (frame.ComponentCount > 1) {
            // Only the chroma of a picture that is converted can have fewer samples.
            if (black >= 0 && !IsFullSize(black) || !converts && !(IsFullSize(cb) && IsFullSize(cr))) return false;
            if (components[luma].H != frame.MaxH || components[luma].V != frame.MaxV ||
                !TryCreateChromaAxis(components[cb].H, frame.MaxH, frame.Width, highQualityChroma, out cbColumns) ||
                !TryCreateChromaAxis(components[cr].H, frame.MaxH, frame.Width, highQualityChroma, out crColumns) ||
                !TryCreateChromaAxis(components[cb].V, frame.MaxV, frame.Height, highQualityChroma, out cbRows) ||
                !TryCreateChromaAxis(components[cr].V, frame.MaxV, frame.Height, highQualityChroma, out crRows)) {
                return false;
            }
        }

        // Every band writes all of its rows, so the output needs no clearing.
        output ??= reduced != null ? new byte[frame.Width * 4]
            : OfficeRasterGuards.AllocateRgba32Uninitialized(frame.Width, frame.Height, JpegDimensionsLimitMessage);
        plan = new BandPlan(frame, mcuRows, output, luma, cb, cr, cbColumns, crColumns, cbRows, crRows) {
            Reduced = reduced, Black = black, Converts = converts, InvertsInks = adobeTransform.HasValue
        };
        return true;

        bool IsFullSize(int component) => components[component].H == frame.MaxH && components[component].V == frame.MaxV;
    }

    private static BandRing[] CreateBandRings(ProgressiveState state) {
        var rings = new BandRing[state.Components.Length];
        for (int i = 0; i < rings.Length; i++) rings[i] = new BandRing(state.Components[i]);
        return rings;
    }

    // Renders a baseline picture while its only scan is read. Band b is complete once the scan
    // row after it is, because interpolated chroma reads one row of the following band.
    private sealed class BaselineBands {
        private readonly BandPlan _plan;
        private readonly BandRing[] _rings;
        private readonly int _bands;

        public BaselineBands(BandPlan plan, BandRing[] rings, int bands) {
            _plan = plan;
            _rings = rings;
            _bands = bands;
        }

        public byte[] Output => _plan.Output;

        public void BeginRow(int row) {
            foreach (BandRing ring in _rings) ring.Select(row);
        }

        public void CompleteRow(int row) {
            if (row > 0) _plan.ComposeBand(row - 1, _rings);
            if (row == _bands - 1) _plan.ComposeBand(row, _rings);
        }
    }

    // Writes the color components of a baseline picture while its only scan is read. Without interpolation a row of blocks needs
    // nothing from its neighbors, and its rows divide by the sampling factors exactly as they do in the whole picture.
    private sealed class BaselineComponentBands {
        private readonly JpegFrame _frame;
        private readonly BaselineComponentState[] _components;
        private readonly bool _transformYccToRgb;
        private readonly int _first, _second, _third;

        public BaselineComponentBands(JpegFrame frame, BaselineComponentState[] components, bool transformYccToRgb) {
            _frame = frame;
            _components = components;
            _transformYccToRgb = transformYccToRgb;
            if (components.Length == 3) FindThreeComponents(frame, transformYccToRgb, out _first, out _second, out _third);
            Output = new byte[checked(frame.Width * frame.Height * components.Length)];
        }

        public byte[] Output { get; }

        public void CompleteRow(int band, CancellationToken cancellationToken) {
            int firstRow = band * _frame.MaxV * 8;
            int rows = Math.Min(_frame.MaxV * 8, _frame.Height - firstRow);
            for (int row = 0; row < rows; row++) {
                if (_components.Length == 1) {
                    Buffer.BlockCopy(_components[0].Buffer, row * _components[0].Stride, Output, (firstRow + row) * _frame.Width, _frame.Width);
                } else {
                    ComposeThreeComponentNearestRow(Output, _frame.Width, row, firstRow + row, _components[_first], _components[_second],
                        _components[_third], _frame.MaxH, _frame.MaxV, _transformYccToRgb, outputRgba: false, cancellationToken);
                }
            }
        }
    }

    // Renders the bands while the final progressive scan is still decoding. The scan reports
    // how many of its MCU rows are complete; a band is rendered once every row it reads,
    // including the neighboring bands used as chroma context, has its final coefficients.
    // Workers take chunks of bands in order, and the decoding thread joins in once the scan
    // ends. The coefficient planes are pooled, so the decoder waits for every worker before
    // it returns them, whether the scan finished or failed.
    private sealed class BandOverlap {
        private const int ChunkBands = 4;
        private readonly BandPlan _plan;
        private readonly ProgressiveState _state;
        private readonly int _bands;
        private readonly int _chunks;
        private readonly int _scanRows;
        // Scan rows a band's last neighbor needs: bands * this, capped at the scan's rows.
        private readonly int _rowsPerBand;
        private readonly CancellationToken _cancellationToken;
        private readonly object _gate = new object();
        private readonly Task[] _tasks;
        private int _nextChunk = -1;
        private int _completedRows;
        // The fewest completed rows any waiting worker needs; the scan takes the lock only then.
        private int _wakeAt = int.MaxValue;
        private bool _stopped;

        private BandOverlap(BandPlan plan, ProgressiveState state, int scanRows, int rowsPerBand, int workers,
            CancellationToken cancellationToken) {
            int bands = state.McuRows;
            _plan = plan;
            _state = state;
            _bands = bands;
            _chunks = (bands + ChunkBands - 1) / ChunkBands;
            _scanRows = scanRows;
            _rowsPerBand = rowsPerBand;
            _cancellationToken = cancellationToken;
            _tasks = new Task[Math.Min(workers - 1, _chunks)];
            for (int i = 0; i < _tasks.Length; i++) {
                _tasks[i] = Task.Factory.StartNew(() => RenderChunks(waitForRows: true), CancellationToken.None,
                    TaskCreationOptions.DenyChildAttach, TaskScheduler.Default);
            }
        }

        public byte[] Output => _plan.Output;

        // Starts the workers when the banded render applies and at least one other worker is available.
        public static BandOverlap? TryStart(JpegFrame frame, ProgressiveState state, int? adobeTransform,
            ScanHeader scan, int scanRows, CancellationToken cancellationToken) {
            // One worker renders after the scan instead, so no plan is allocated for it here.
            if (GetBandWorkers(frame, state.McuRows) <= 1) return null;
            if (!TryCreateBandPlan(frame, state, adobeTransform, out BandPlan? plan, out int workers) ||
                plan == null || workers <= 1) return null;
            // An interleaved scan row is one band of every component; a single-component row is one block row.
            int rowsPerBand = scan.ComponentIndices.Length == 1 ? frame.Components[scan.ComponentIndices[0]].V : 1;
            return new BandOverlap(plan, state, scanRows, rowsPerBand, workers, cancellationToken);
        }

        // Called by the scan after each of its MCU rows; the coefficients of those rows are final.
        // Both sides publish with a full fence before reading the other's field, so a worker that
        // registers its row count either sees these rows or is woken for them.
        public void Publish(int completedRows) {
            Interlocked.Exchange(ref _completedRows, completedRows);
            if (completedRows < Volatile.Read(ref _wakeAt)) return;
            lock (_gate) {
                _wakeAt = int.MaxValue;
                Monitor.PulseAll(_gate);
            }
        }

        // The scan has ended: render what is left on this thread too, then wait for the workers.
        public void Finish() {
            Publish(int.MaxValue);
            try {
                RenderChunks(waitForRows: false);
            } finally {
                WaitForWorkers(observeFailures: true);
            }
        }

        // The scan failed: stop handing out chunks and wait for the workers before the buffers are returned.
        public void Stop() {
            lock (_gate) {
                _stopped = true;
                Monitor.PulseAll(_gate);
            }
            WaitForWorkers(observeFailures: false);
        }

        private void WaitForWorkers(bool observeFailures) {
            List<Exception>? failures = null;
            foreach (Task task in _tasks) {
                try {
                    task.Wait();
                } catch (AggregateException exception) {
                    if (observeFailures) (failures ??= new List<Exception>()).AddRange(exception.InnerExceptions);
                }
            }
            if (failures == null) return;
            _cancellationToken.ThrowIfCancellationRequested();
            if (failures.Count == 1) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failures[0]).Throw();
            throw new AggregateException(failures);
        }

        private void RenderChunks(bool waitForRows) {
            BandRing[]? rings = null;
            while (true) {
                int chunk = Interlocked.Increment(ref _nextChunk);
                if (chunk >= _chunks) return;
                int firstBand = chunk * ChunkBands;
                int endBand = Math.Min(_bands, firstBand + ChunkBands);
                if (waitForRows && !WaitForBand(endBand - 1)) return;
                _plan.RenderBands(firstBand, endBand, rings ??= CreateBandRings(_state), _cancellationToken);
            }
        }

        private bool WaitForBand(int band) {
            int needed = (int)Math.Min((long)(band + 2) * _rowsPerBand, _scanRows);
            if (Volatile.Read(ref _completedRows) >= needed) return true;
            lock (_gate) {
                while (!_stopped) {
                    int wakeAt;
                    do {
                        wakeAt = _wakeAt;
                        if (wakeAt <= needed) break;
                    } while (Interlocked.CompareExchange(ref _wakeAt, needed, wakeAt) != wakeAt);
                    if (Volatile.Read(ref _completedRows) >= needed) return true;
                    _cancellationToken.ThrowIfCancellationRequested();
                    Monitor.Wait(_gate, 50);
                }
                return false;
            }
        }
    }

    private sealed class BandPlan {
        private readonly JpegFrame _frame;
        private readonly int _mcuRows;
        // The whole picture, or one row of a picture that is reduced.
        private readonly byte[] _output;
        public byte[] Output => Reduced?.Image.PixelBuffer ?? _output;
        public OfficeReducedImageRows? Reduced { get; set; }
        // The black component of a CMYK picture, or -1.
        public int Black { get; set; } = -1;
        // False when the samples are RGB or CMYK already.
        public bool Converts { get; set; } = true;
        public bool InvertsInks { get; set; }
        // Component indices; a grayscale picture has no chroma.
        private readonly int _luma;
        private readonly int _cb;
        private readonly int _cr;
        private readonly ChromaAxis? _cbColumns;
        private readonly ChromaAxis? _crColumns;
        private readonly ChromaAxis? _cbRows;
        private readonly ChromaAxis? _crRows;

        public BandPlan(JpegFrame frame, int mcuRows, byte[] output, int luma, int cb, int cr,
            ChromaAxis? cbColumns, ChromaAxis? crColumns, ChromaAxis? cbRows, ChromaAxis? crRows) {
            _frame = frame;
            _mcuRows = mcuRows;
            _output = output;
            _luma = luma;
            _cb = cb;
            _cr = cr;
            _cbColumns = cbColumns;
            _crColumns = crColumns;
            _cbRows = cbRows;
            _crRows = crRows;
        }

        // Renders bands [firstBand, endBand) with worker-local band buffers. Bands just
        // outside the range are transformed again here as chroma context.
        // A worker can pass the same rings for several ranges: a slot is reused only for the band it
        // already holds, and bands are rendered only once their coefficients are final.
        public void RenderBands(int firstBand, int endBand, BandRing[] rings, CancellationToken cancellationToken) {
            for (int band = firstBand; band < endBand; band++) {
                cancellationToken.ThrowIfCancellationRequested();
                for (int neighbor = band - 1; neighbor <= band + 1; neighbor++) {
                    if (neighbor < 0 || neighbor >= _mcuRows) continue;
                    foreach (BandRing ring in rings) ring.Load(neighbor);
                }
                ComposeBand(band, rings);
            }
        }

        // Converts one band whose own samples and neighboring chroma rows are in the rings, given in component order.
        public void ComposeBand(int band, BandRing[] rings) {
            int bandHeight = _frame.MaxV * 8;
            int width = _frame.Width;
            int firstRow = band * bandHeight;
            int endRow = Math.Min(_frame.Height, firstRow + bandHeight);
            BandRing lumaRing = rings[_luma];
            for (int y = firstRow; y < endRow; y++) {
                lumaRing.Locate(y, out byte[] luma, out int lumaOffset);
                int target = Reduced == null ? y * width * 4 : 0;
                if (_cb < 0) {
                    for (int x = 0; x < width; x++, target += 4) {
                        _output[target] = _output[target + 1] = _output[target + 2] = luma[lumaOffset + x];
                        _output[target + 3] = byte.MaxValue;
                    }
                    Reduced?.Add(_output, y, CancellationToken.None);
                    continue;
                }
                if (!Converts) {
                    CopyRow(rings[_luma], y, target);
                    CopyRow(rings[_cb], y, target + 1);
                    CopyRow(rings[_cr], y, target + 2);
                    if (Black < 0) for (int x = 0; x < width; x++) _output[target + x * 4 + 3] = byte.MaxValue;
                    else FinishInks(rings[Black], y, target);
                    Reduced?.Add(_output, y, CancellationToken.None);
                    continue;
                }
                rings[_cb].Locate(_cbRows!.First[y], out byte[] cbTop, out int cbTopOffset);
                rings[_cb].Locate(_cbRows.Second[y], out byte[] cbBottom, out int cbBottomOffset);
                rings[_cr].Locate(_crRows!.First[y], out byte[] crTop, out int crTopOffset);
                rings[_cr].Locate(_crRows.Second[y], out byte[] crBottom, out int crBottomOffset);
                ComposeYccRow(_output, target, width, outputRgba: true, luma, lumaOffset,
                    new ChromaRows(cbTop, cbTopOffset, cbBottom, cbBottomOffset, _cbRows.Weight[y], _cbColumns!),
                    new ChromaRows(crTop, crTopOffset, crBottom, crBottomOffset, _crRows.Weight[y], _crColumns!));
                if (Black >= 0) FinishInks(rings[Black], y, target);
                Reduced?.Add(_output, y, CancellationToken.None);
            }
        }

        private void CopyRow(BandRing ring, int y, int target) {
            ring.Locate(y, out byte[] samples, out int offset);
            for (int x = 0; x < _frame.Width; x++, target += 4) _output[target] = samples[offset + x];
        }

        // Adds black and turns the samples into amounts of ink as ComposeColorComponents does: conversion from YCCK leaves the
        // complement of the first three inks, and Adobe files store the complement of all four.
        private void FinishInks(BandRing black, int y, int target) {
            CopyRow(black, y, target + 3);
            int colors = Converts != InvertsInks ? 255 : 0, key = InvertsInks ? 255 : 0;
            for (int x = 0; x < _frame.Width; x++, target += 4) {
                _output[target] ^= (byte)colors;
                _output[target + 1] ^= (byte)colors;
                _output[target + 2] ^= (byte)colors;
                _output[target + 3] ^= (byte)key;
            }
        }
    }

    // Three one-band sample buffers for a component, slot = band % 3.
    private sealed class BandRing {
        private readonly ProgressiveComponentState? _component;
        private readonly byte[][] _buffers = new byte[3][];
        private readonly int[] _bands = { -1, -1, -1 };
        private readonly int _bandRows;

        // The state whose Buffer is the selected band.
        public BaselineComponentState Samples { get; }

        // Callers reserve the three bands before they create a ring.
        public BandRing(Component component, int blocksPerRow, ref long aggregateBytes) {
            _bandRows = component.V * 8;
            Samples = new BaselineComponentState(component, blocksPerRow, component.V, ref aggregateBytes);
            _buffers[0] = Samples.Buffer;
            for (int slot = 1; slot < _buffers.Length; slot++) {
                _buffers[slot] = new byte[OfficeRasterGuards.EnsureByteArrayLength(Samples.Buffer.Length, ref aggregateBytes, JpegDimensionsLimitMessage)];
            }
        }

        public BandRing(ProgressiveComponentState component) {
            _component = component;
            _bandRows = component.Component.V * 8;
            long reserved = 0L;
            Samples = new BaselineComponentState(component.Component, component.BlocksPerRow, component.Component.V, ref reserved);
            _buffers[0] = Samples.Buffer;
            for (int slot = 1; slot < _buffers.Length; slot++) _buffers[slot] = new byte[Samples.Buffer.Length];
        }

        public void Select(int band) => Samples.Buffer = _buffers[band % 3];

        public void Load(int band) {
            int slot = band % 3;
            if (_bands[slot] == band) return;
            BaselineComponentState samples = Samples;
            Select(band);
            _component!.ReadBand(band);
            int verticalBlocks = _component.Component.V;
            for (int row = 0; row < verticalBlocks; row++) {
                int blockY = band * verticalBlocks + row;
                for (int blockX = 0; blockX < _component.BlocksPerRow; blockX++) {
                    int baseIndex = _component.GetBlockOffset(blockX, blockY);
                    Dequantize(_component.Coeffs, baseIndex, _component.Quantization, samples.BlockCoeffs);
                    WriteDctBlock(samples, blockX, row);
                }
            }
            _bands[slot] = band;
        }

        // Component sample row to its band buffer and row offset.
        public void Locate(int row, out byte[] samples, out int offset) {
            int band = row / _bandRows;
            samples = _buffers[band % 3];
            offset = (row - band * _bandRows) * Samples.Stride;
        }
    }
}
