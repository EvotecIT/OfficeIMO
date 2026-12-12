using System.Diagnostics;
using System.Text.Json;
using OfficeIMO.Project;

/// <summary>Measures two ways of answering the same native inventory query on an in-memory input.</summary>
internal static class NativeInventory {
    internal static int Run(string path, int iterations) {
        if (iterations is < 1 or > 10000) throw new ArgumentOutOfRangeException(nameof(iterations));
        var options = ProjectLoadOptions.UntrustedDefaults;
        if (new FileInfo(path).Length > options.MaxInputBytes) throw new InvalidDataException("Input exceeds the inspection budget.");
        var bytes = File.ReadAllBytes(path);
        using var stream = new MemoryStream(bytes, writable: false);
        ProjectNativeInfo Full() {
            using var document = ProjectDocument.Load(stream, options);
            return document.NativeInfo ?? throw new InvalidDataException("Expected a native file.");
        }
        ProjectNativeInfo Inventory() => ProjectNativeInfo.Read(stream, options);
        var expected = Full();
        void Check(ProjectNativeInfo info) {
            if (stream.Position != 0 || info.Generation != expected.Generation || info.IsTemplate != expected.IsTemplate ||
                info.ProducerVersion != expected.ProducerVersion || info.HasMacroStorage != expected.HasMacroStorage ||
                info.HasSignatureStorage != expected.HasSignatureStorage || info.HasEmbeddedContent != expected.HasEmbeddedContent ||
                !info.Streams.SequenceEqual(expected.Streams, StreamComparer.Instance))
                throw new InvalidDataException("Inconsistent native inventory or stream position.");
        }
        object Measure(Func<ProjectNativeInfo> read) {
            for (int i = 0; i < 3; i++) Check(read());
            long before = GC.GetAllocatedBytesForCurrentThread();
            var timer = Stopwatch.StartNew();
            for (int i = 0; i < iterations; i++) Check(read());
            timer.Stop();
            long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
            return new { elapsedMs = timer.Elapsed.TotalMilliseconds, allocatedBytes = allocated, filesPerSecond = iterations / timer.Elapsed.TotalSeconds };
        }
        Console.WriteLine(JsonSerializer.Serialize(new {
            file = Path.GetFileName(path), inputBytes = bytes.Length, iterations, streams = expected.Streams.Count,
            full = Measure(Full), metadata = Measure(Inventory)
        }));
        return 0;
    }

    private sealed class StreamComparer : IEqualityComparer<ProjectNativeStreamInfo> {
        internal static readonly StreamComparer Instance = new();
        public bool Equals(ProjectNativeStreamInfo? a, ProjectNativeStreamInfo? b) =>
            a?.Path == b?.Path && a?.Length == b?.Length && a?.Presentation == b?.Presentation && a?.Content == b?.Content;
        public int GetHashCode(ProjectNativeStreamInfo stream) => stream.Path.GetHashCode();
    }
}
