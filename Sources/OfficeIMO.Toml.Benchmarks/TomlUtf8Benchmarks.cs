using System.Text;
using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Toml.Benchmarks;

/// <summary>Load the same UTF-8 bytes into native documents. Content checks run outside the timed operations.</summary>
[MemoryDiagnoser]
public class TomlUtf8Benchmarks {
    private byte[][] _inputs = Array.Empty<byte[]>();

    [ParamsAllValues]
    public TomlWorkload Workload { get; set; }

    [GlobalSetup]
    public void Setup() {
        string[] texts = TomlWorkloads.Get(Workload);
        Validate(texts);
        _inputs = texts.Select(Encoding.UTF8.GetBytes).ToArray();
    }

    internal static void Validate(string[] texts) {
        foreach (string text in texts) {
            var bytes = Encoding.UTF8.GetBytes(text);
            using var stream = new MemoryStream(bytes, writable: false);
            using var document = TomlDocument.Load(stream);
            using var direct = TomlDocument.Load(bytes);
            var peer = TomlLibraries.LoadCsToml(bytes);
            var expected = TomlContentCheck.LeavesTomlyn(TomlLibraries.LoadTomlyn(text));
            string? mismatch = TomlContentCheck.Compare("OfficeIMO stream", expected, TomlContentCheck.LeavesOfficeIMO(document))
                ?? TomlContentCheck.Compare("OfficeIMO UTF-8", expected, TomlContentCheck.LeavesOfficeIMO(direct))
                ?? TomlContentCheck.Compare("CsToml UTF-8", expected, TomlContentCheck.LeavesCsToml(peer))
                ?? TomlContentCheck.Compare("Meziantou.Framework.Toml UTF-8", expected, TomlContentCheck.LeavesMeziantou(bytes));
            if (mismatch != null) throw new InvalidDataException(mismatch);
        }
    }

    [Benchmark(Baseline = true)]
    public void CsTomlBytes() {
        foreach (var bytes in _inputs) {
            GC.KeepAlive(TomlLibraries.LoadCsToml(bytes));
        }
    }

    [Benchmark]
    public long MeziantouUtf8WithValues() {
        long count = 0;
        foreach (var bytes in _inputs) {
            using var document = TomlLibraries.LoadMeziantou(bytes);
            count += TomlLibraries.CountMeziantou(document.RootElement);
        }
        return count;
    }

    [Benchmark]
    public long OfficeIMOTomlUtf8WithValues() {
        long count = 0;
        foreach (var bytes in _inputs) {
            using var document = TomlDocument.Load(bytes);
            count += TomlLibraries.CountOfficeIMO(document.Root);
        }
        return count;
    }

    [Benchmark]
    public long OfficeIMOTomlBytesWithValues() {
        long count = 0;
        foreach (var bytes in _inputs) {
            using var stream = new MemoryStream(bytes, writable: false);
            using var document = TomlDocument.Load(stream);
            count += TomlLibraries.CountOfficeIMO(document.Root);
        }
        return count;
    }
}
