namespace OfficeIMO.Markdown;

/// <summary>Bulk adds and read-only views for the model's <see cref="IList{T}"/> collections, which are backed by <see cref="List{T}"/>.</summary>
internal static class MarkdownListExtensions {
    internal static void AddRange<T>(this IList<T> list, IEnumerable<T> items) {
        if (list is List<T> concrete) {
            concrete.AddRange(items);
            return;
        }

        foreach (T item in items) list.Add(item);
    }

    internal static IReadOnlyList<T> AsReadOnlyList<T>(this IList<T> list) =>
        list as IReadOnlyList<T> ?? new List<T>(list);
}
