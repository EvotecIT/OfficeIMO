namespace OfficeIMO.Html;

internal static class HtmlRenderSequences {
    /// <summary>
    /// Projects a list without allocating an iterator when it is empty. Most boxes carry no floats, forced breaks
    /// or repeated groups, yet every wrapper translates those lists. The list must not change before enumeration.
    /// </summary>
    internal static IEnumerable<TResult> Project<TSource, TResult>(this IReadOnlyList<TSource> source, Func<TSource, TResult> selector) =>
        source.Count == 0 ? Array.Empty<TResult>() : source.Select(selector);

    /// <summary>Treats an empty collection as omitted, so that its owner keeps the shared empty list.</summary>
    internal static IEnumerable<T>? NullIfEmpty<T>(IEnumerable<T>? source) =>
        source is ICollection<T> { Count: 0 } ? null : source;
}
