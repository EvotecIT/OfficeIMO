using System.Reflection;

namespace OfficeIMO.Archives.Tests;

/// <summary>Resolves theory data written as <c>nameof(ArchiveFormat.X)</c>, since attribute arguments must be constants.</summary>
internal static class ArchiveTestFormats {
    internal static ArchiveFormat Named(string name) =>
        (ArchiveFormat)(typeof(ArchiveFormat).GetProperty(name, BindingFlags.Public | BindingFlags.Static)
            ?? throw new ArgumentException("Unknown archive format " + name + ".", nameof(name))).GetValue(null)!;
}
