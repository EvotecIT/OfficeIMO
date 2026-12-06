#if NET8_0_OR_GREATER

namespace OfficeIMO.Csv;

internal static partial class CsvParser
{
    private static CsvStringCache? _availableStringCache;

    /// <summary>Leases storage exclusively while preserving a separate string cache for every read.</summary>
    private static CsvStringCache? RentStringCacheWorkspace(CsvParsingSettings options)
    {
        if (!options.InternStrings) return null;
        return Interlocked.Exchange(ref _availableStringCache, null) ?? CreateStringCache(options);
    }

    /// <summary>Reuses the table only after every source has dropped its alias and all strings are cleared.</summary>
    private static void ReturnStringCacheWorkspace(CsvStringCache? cache)
    {
        if (cache is null) return;
        cache.Clear();
        Interlocked.CompareExchange(ref _availableStringCache, cache, null);
    }
}
#endif
