using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Filters;
using BenchmarkDotNet.Running;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Archives.Benchmarks.Comparisons;

/// <summary>Leaves out the formats a library doesn't have, so only the declared cells of a comparison run.</summary>
internal abstract class ComparisonCellsConfig : ManualConfig {
    private const string LibraryCategory = "library:";

    protected ComparisonCellsConfig(string parameter, Func<string, string, bool> supports) =>
        AddFilter(new SimpleFilter(benchmark => supports(Library(benchmark), (string)benchmark.Parameters[parameter])));

    private static string Library(BenchmarkCase benchmark) =>
        benchmark.Descriptor.Categories.Single(static category => category.StartsWith(LibraryCategory, StringComparison.Ordinal))[LibraryCategory.Length..];
}

/// <summary>Checks and records one library's output before anything is timed.</summary>
internal static class ComparisonValidation {
    internal static void Record(string library, string variant, Func<string> validate) {
        string detail;
        try {
            detail = validate();
        } catch (Exception exception) {
            BenchmarkOutputValidationLog.Failed(library, $"{variant}; {exception.Message}", "Default");
            throw;
        }
        BenchmarkOutputValidationLog.Passed(library, $"{variant}; {detail}", "Default");
    }

    internal static void Require(bool condition, string problem) {
        if (!condition) throw new InvalidDataException(problem);
    }

    /// <summary>Every lane must notice a changed byte, so no library is timed without the check that the others make.</summary>
    internal static void RequireRejected(Action read, string what) {
        try {
            read();
        } catch (Exception) {
            return;
        }
        throw new InvalidDataException(what + " was accepted although one byte was changed.");
    }

    /// <summary>Changes one byte of content that a compressor stored as it is, which only a checksum can reveal.</summary>
    internal static byte[] DamageStoredContent(byte[] compressed, byte[] content) {
        byte[] damaged = (byte[])compressed.Clone();
        // Skips the start, where the first block may still be compressed.
        for (int offset = content.Length / 4; offset + 64 < content.Length; offset += 4096) {
            int found = damaged.AsSpan().IndexOf(content.AsSpan(offset, 64));
            if (found < 0) continue;
            damaged[found + 32] ^= 1;
            return damaged;
        }
        throw new InvalidDataException("The incompressible content was not stored as it is.");
    }
}
