namespace OfficeIMO.Pdf;

internal static class ReadOnlyListConversions {
    /// <summary>Projects every item of a read-only list into a new list.</summary>
    internal static System.Collections.Generic.List<TOutput> ConvertAll<TInput, TOutput>(this System.Collections.Generic.IReadOnlyList<TInput> source, System.Func<TInput, TOutput> converter) {
        var result = new System.Collections.Generic.List<TOutput>(source.Count);
        for (int i = 0; i < source.Count; i++) result.Add(converter(source[i]));
        return result;
    }
}
