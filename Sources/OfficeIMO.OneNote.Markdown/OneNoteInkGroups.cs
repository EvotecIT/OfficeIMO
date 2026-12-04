using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote.Markdown;

/// <summary>
/// OneNote stores a freehand drawing as one ink element per stroke group, each placed by its own layout offset.
/// Projections show a run of consecutive positioned ink elements as one drawing, keeping their relative placement.
/// </summary>
internal static class OneNoteInkGroups {
    private static readonly ConditionalWeakTable<OneNoteInk, Entry> Cache = new ConditionalWeakTable<OneNoteInk, Entry>();

    internal static IReadOnlyList<OneNoteElement> Group(IEnumerable<OneNoteElement> elements) {
        var source = elements as IList<OneNoteElement> ?? elements.ToList();
        List<OneNoteElement>? result = null;
        for (int index = 0; index < source.Count;) {
            int end = index;
            while (end < source.Count && IsPositionedInk(source[end])) end++;
            if (end - index >= 2) {
                result ??= new List<OneNoteElement>(source.Take(index));
                result.Add(Merge(source, index, end));
                index = end;
                continue;
            }
            result?.Add(source[index]);
            index++;
        }
        return result ?? (source as IReadOnlyList<OneNoteElement> ?? source.ToList());
    }

    private static bool IsPositionedInk(OneNoteElement element) =>
        element is OneNoteInk ink && ink.Strokes.Count > 0 && ink.Layout?.X.HasValue == true && ink.Layout.Y.HasValue;

    private static OneNoteInk Merge(IList<OneNoteElement> source, int start, int end) {
        var inks = new OneNoteInk[end - start];
        for (int index = start; index < end; index++) inks[index - start] = (OneNoteInk)source[index];
        OfficeInkStroke[] strokes = inks.SelectMany(ink => ink.Strokes).ToArray();
        if (Cache.TryGetValue(inks[0], out Entry? cached) && cached.Matches(inks, strokes)) return cached.Merged;

        double left = inks.Min(ink => ink.Layout!.X!.Value);
        double top = inks.Min(ink => ink.Layout!.Y!.Value);
        var merged = new OneNoteInk { Layout = new OneNoteLayout { X = left, Y = top } };
        foreach (OneNoteInk ink in inks) {
            OfficeTransform offset = OfficeTransform.Translate(ink.Layout!.X!.Value - left, ink.Layout.Y!.Value - top);
            foreach (OfficeInkStroke stroke in ink.Strokes) {
                OfficeInkStroke clone = stroke.Clone();
                clone.Transform = (clone.Transform ?? OfficeTransform.Identity).Then(offset);
                merged.Ink.Add(clone);
            }
        }
        Cache.Remove(inks[0]);
        Cache.Add(inks[0], new Entry(inks, strokes, merged));
        return merged;
    }

    private sealed class Entry {
        private readonly OneNoteInk[] _inks;
        private readonly OfficeInkStroke[] _strokes;
        private readonly (double X, double Y)[] _offsets;

        internal Entry(OneNoteInk[] inks, OfficeInkStroke[] strokes, OneNoteInk merged) {
            _inks = inks;
            _strokes = strokes;
            _offsets = Offsets(inks);
            Merged = merged;
        }

        private static (double X, double Y)[] Offsets(OneNoteInk[] inks) =>
            inks.Select(ink => (ink.Layout!.X!.Value, ink.Layout.Y!.Value)).ToArray();

        internal OneNoteInk Merged { get; }

        internal bool Matches(OneNoteInk[] inks, OfficeInkStroke[] strokes) =>
            inks.Length == _inks.Length && strokes.Length == _strokes.Length &&
            inks.Zip(_inks, ReferenceEquals).All(same => same) &&
            strokes.Zip(_strokes, ReferenceEquals).All(same => same) &&
            Offsets(inks).SequenceEqual(_offsets);
    }
}
