namespace OfficeIMO.Markdown;

/// <summary>Bulk adds, validated inserts and read-only views for the model's child lists.</summary>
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

    /// <summary>
    /// Adds <paramref name="item"/> at the end of <paramref name="list"/>, or inserts it at <paramref name="index"/>
    /// (0..Count), and returns it. Backs the public <c>Add*(item, index)</c> methods of the model types.
    /// </summary>
    internal static T AddChild<T>(this List<T> list, T item, int? index, string itemParameterName = "item") where T : class {
        if (item == null) {
            throw new ArgumentNullException(itemParameterName);
        }

        if (index is int position) {
            if (position < 0 || position > list.Count) {
                throw new ArgumentOutOfRangeException(nameof(index), position, "Index must be between 0 and the number of items.");
            }

            list.Insert(position, item);
        } else {
            list.Add(item);
        }

        return item;
    }
}
