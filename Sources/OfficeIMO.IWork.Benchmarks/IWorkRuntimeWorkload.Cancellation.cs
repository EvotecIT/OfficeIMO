using System.Diagnostics;
using OfficeIMO.Excel.IWork;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.Word.IWork;

namespace OfficeIMO.IWork.Benchmarks;

public sealed partial class IWorkRuntimeWorkload {
    private IWorkKeynoteDocument? _nativeCopyDocument;
    /// <summary>Gets the deterministic encoded package hash for the owned one-slide cancellation model.</summary>
    public string? NativeCopyInputSha256 { get; private set; }
    /// <summary>Gets the encoded size of the owned one-slide cancellation model.</summary>
    public long NativeCopyInputBytes { get; private set; }
    /// <summary>Prepares operation-specific input and releases previous results outside measurement.</summary>
    public void Prepare(string operation) {
        ReleaseResults();
        if (IsPhaseCancellation(operation)) PreparePhaseCancellation(operation);
        if (operation == "CancelDuringNativeCopy" && _kind == IWorkDocumentKind.Keynote && _nativeCopyDocument is null) {
            _nativeCopyDocument = IWorkKeynoteDocument.Create();
            _nativeCopyDocument.AddSlide().AddText(new string('a', 150_000), OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(960), OfficeLength.Points(540));
            byte[] bytes = _nativeCopyDocument.ToBytes();
            NativeCopyInputBytes = bytes.LongLength;
            NativeCopyInputSha256 = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        }
    }
    /// <summary>Gets whether the selected operation observed its cancellation request.</summary>
    public bool CancellationObserved { get; private set; }
    /// <summary>Gets bytes read or written before requesting cancellation.</summary>
    public long CancellationProcessedBytes { get; private set; }
    /// <summary>Gets all operation I/O observed before cancellation was reported, including any subsequent I/O.</summary>
    public long CancellationTotalIoBytes { get; private set; }
    /// <summary>Gets time from the synchronous I/O cancellation request to its observed exception.</summary>
    public double CancellationLatencyMs { get; private set; }

    private void ExecuteCancellation(string operation) {
        using var cancellation = new CancellationTokenSource();
        using var stream = operation == "CancelDuringNativeCopy"
            ? new CancellationIoStream(cancellation)
            : new CancellationIoStream(_input, cancellation);
        try {
            switch (operation) {
                case "CancelDuringLoad":
                    IWorkSourceDocument.Load(stream, new() { ExpectedKind = _kind }, cancellation.Token);
                    break;
                case "CancelDuringConvert":
                    using (IDisposable result = _kind switch {
                        IWorkDocumentKind.Pages => IWorkSourceDocument.Load(stream, new() { ExpectedKind = IWorkDocumentKind.Pages }, cancellation.Token).ConvertToWord(cancellationToken: cancellation.Token),
                        IWorkDocumentKind.Numbers => IWorkSourceDocument.Load(stream, new() { ExpectedKind = IWorkDocumentKind.Numbers }, cancellation.Token).ConvertToExcel(cancellationToken: cancellation.Token),
                        IWorkDocumentKind.Keynote => IWorkSourceDocument.Load(stream, new() { ExpectedKind = IWorkDocumentKind.Keynote }, cancellation.Token).ConvertToPowerPoint(cancellationToken: cancellation.Token),
                        _ => throw new InvalidOperationException()
                    }) { }
                    break;
                case "CancelDuringNativeCopy" when _kind == IWorkDocumentKind.Keynote:
                    (_nativeCopyDocument ?? throw new InvalidOperationException("Prepare the native-copy operation first."))
                        .Save(stream, cancellationToken: cancellation.Token);
                    break;
                default: throw new ArgumentException("Unknown or incompatible cancellation operation.", nameof(operation));
            }
            throw new InvalidDataException("The operation completed without observing cancellation.");
        } catch (OperationCanceledException) {
            long observed = Stopwatch.GetTimestamp();
            if (!cancellation.IsCancellationRequested || stream.RequestedAt == 0 || stream.ProcessedBytes == 0
                || !stream.CanRead || !stream.CanWrite && operation == "CancelDuringNativeCopy")
                throw new InvalidDataException("The operation did not preserve the caller stream after active cancellation.");
            CancellationObserved = true;
            CancellationProcessedBytes = stream.RequestedProcessedBytes;
            CancellationTotalIoBytes = stream.ProcessedBytes;
            CancellationLatencyMs = Stopwatch.GetElapsedTime(stream.RequestedAt, observed).TotalMilliseconds;
            // The writer owns its chunk size; the copy must stop after the write that requested cancellation, with data left.
            if (operation == "CancelDuringNativeCopy"
                && (stream.Length != stream.RequestedProcessedBytes || stream.Length >= NativeCopyInputBytes))
                throw new InvalidDataException("Native copying continued beyond its first cancelled chunk.");
        }
    }

    private sealed class CancellationIoStream : MemoryStream {
        // A save to a stream that can seek always finishes once it starts, so the native copy writes to one that can't.
        public override bool CanSeek => !CanWrite;
        private readonly CancellationTokenSource _cancellation;
        internal long RequestedAt { get; private set; }
        internal long RequestedProcessedBytes { get; private set; }
        internal long ProcessedBytes { get; private set; }
        internal CancellationIoStream(CancellationTokenSource cancellation) => _cancellation = cancellation;
        internal CancellationIoStream(byte[] bytes, CancellationTokenSource cancellation) : base(bytes, writable: false) => _cancellation = cancellation;
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count); RequestAfterIo(read); return read;
        }
        public override int Read(Span<byte> buffer) {
            int read = base.Read(buffer); RequestAfterIo(read); return read;
        }
        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count); RequestAfterIo(count);
        }
        private void RequestAfterIo(int count) {
            ProcessedBytes += count;
            if (count <= 0 || RequestedAt != 0) return;
            RequestedProcessedBytes = ProcessedBytes;
            RequestedAt = Stopwatch.GetTimestamp();
            _cancellation.Cancel();
        }
    }
}
