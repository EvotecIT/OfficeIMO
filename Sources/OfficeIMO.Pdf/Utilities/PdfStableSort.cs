using System.Buffers;

namespace OfficeIMO.Pdf;

/// <summary>
/// In-place stable sorts. Equal items keep their original order, the same result as LINQ ordering, without
/// copying the source into key and index buffers.
/// </summary>
internal static class PdfStableSort {
    private const int InsertionSortLimit = 16;

    internal static void Sort<T>(T[] items, Comparison<T> comparison) => Sort(items.AsSpan(), comparison);

    internal static void Sort<T>(List<T> items, Comparison<T> comparison) {
        if (items.Count < 2) return;
#if NET5_0_OR_GREATER
        Sort(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(items), comparison);
#else
        T[] buffer = ArrayPool<T>.Shared.Rent(items.Count);
        try {
            items.CopyTo(buffer);
            Span<T> span = buffer.AsSpan(0, items.Count);
            Sort(span, comparison);
            for (int index = 0; index < span.Length; index++) items[index] = span[index];
        } finally {
            ArrayPool<T>.Shared.Return(buffer, clearArray: true);
        }
#endif
    }

    internal static void Sort<T>(Span<T> items, Comparison<T> comparison) {
        if (items.Length < 2) return;
        if (items.Length <= InsertionSortLimit) {
            InsertionSort(items, comparison);
            return;
        }
        T[] buffer = ArrayPool<T>.Shared.Rent((items.Length + 1) / 2);
        try {
            MergeSort(items, buffer, comparison);
        } finally {
#if NET5_0_OR_GREATER
            ArrayPool<T>.Shared.Return(buffer, System.Runtime.CompilerServices.RuntimeHelpers.IsReferenceOrContainsReferences<T>());
#else
            ArrayPool<T>.Shared.Return(buffer, clearArray: true);
#endif
        }
    }

    private static void MergeSort<T>(Span<T> items, T[] buffer, Comparison<T> comparison) {
        if (items.Length <= InsertionSortLimit) {
            InsertionSort(items, comparison);
            return;
        }
        int middle = items.Length / 2;
        Span<T> left = items.Slice(0, middle);
        Span<T> right = items.Slice(middle);
        MergeSort(left, buffer, comparison);
        MergeSort(right, buffer, comparison);
        if (comparison(left[left.Length - 1], right[0]) <= 0) return;
        Span<T> pending = buffer.AsSpan(0, middle);
        left.CopyTo(pending);
        int leftIndex = 0, rightIndex = middle, target = 0;
        while (leftIndex < pending.Length && rightIndex < items.Length) {
            // Take from the right half only when strictly smaller, so equal items keep their order.
            if (comparison(items[rightIndex], pending[leftIndex]) < 0) items[target++] = items[rightIndex++];
            else items[target++] = pending[leftIndex++];
        }
        while (leftIndex < pending.Length) items[target++] = pending[leftIndex++];
    }

    private static void InsertionSort<T>(Span<T> items, Comparison<T> comparison) {
        for (int index = 1; index < items.Length; index++) {
            T item = items[index];
            int position = index - 1;
            while (position >= 0 && comparison(items[position], item) > 0) {
                items[position + 1] = items[position];
                position--;
            }
            items[position + 1] = item;
        }
    }
}
