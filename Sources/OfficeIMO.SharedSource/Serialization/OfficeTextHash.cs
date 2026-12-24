namespace OfficeIMO.Serialization;

/// <summary>Hashes keys that come from input files.</summary>
internal static class OfficeTextHash {
#if !NETCOREAPP3_0_OR_GREATER
    private static readonly uint Seed = (uint)Guid.NewGuid().GetHashCode();
#endif

    /// <summary>
    /// Returns a hash that differs between processes, so crafted keys cannot be made to collide. .NET Core randomizes
    /// string hashes itself; .NET Framework does not, so older frameworks use FNV-1a with a per-process seed.
    /// </summary>
    public static int Compute(ReadOnlySpan<char> text) {
#if NETCOREAPP3_0_OR_GREATER
        return string.GetHashCode(text);
#else
        uint hash = 2166136261 ^ Seed;
        foreach (char ch in text) hash = (hash ^ ch) * 16777619;
        return (int)(hash ^ (hash >> 15));
#endif
    }
}
