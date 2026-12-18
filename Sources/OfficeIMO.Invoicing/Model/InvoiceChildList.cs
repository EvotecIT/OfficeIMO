namespace OfficeIMO.Invoicing;

// Shared validation for the Add* methods that insert into a model's child lists.
internal static class InvoiceChildList {
    internal static T Add<T>(List<T> list, T item, int? index, string parameterName) where T : class {
        if (item == null) throw new ArgumentNullException(parameterName);
        if (index is int position) {
            if (position < 0 || position > list.Count) throw new ArgumentOutOfRangeException(nameof(index), position, "Index must be between 0 and the number of items.");
            list.Insert(position, item);
        } else {
            list.Add(item);
        }
        return item;
    }

    internal static bool Remove<T>(List<T> list, T item, string parameterName) where T : class {
        if (item == null) throw new ArgumentNullException(parameterName);
        return list.Remove(item);
    }
}
