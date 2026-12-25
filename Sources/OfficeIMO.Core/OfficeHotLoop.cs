using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

/// <summary>
/// Compilation of loops that one page or image already keeps busy, long before the runtime would
/// replace their first, unoptimized version. Older targets have no such setting and compile as usual.
/// </summary>
internal static class OfficeHotLoop {
#if NET8_0_OR_GREATER
    internal const MethodImplOptions Optimized = MethodImplOptions.AggressiveOptimization;
#else
    internal const MethodImplOptions Optimized = default;
#endif
}
