using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote.Markdown;

/// <summary>
/// OneNote stores a freehand drawing as one ink element per stroke group, each placed by its own layout offset.
/// Projections show a run of consecutive positioned ink elements as one drawing, keeping their relative placement.
/// </summary>
internal static class OneNoteInkGroups {
    private static readonly ConditionalWeakTable<OneNoteInk, Entry> Cache = new ConditionalWeakTable<OneNoteInk, Entry>();
    private static readonly object CacheLock = new object();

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
        lock (CacheLock) {
            if (Cache.TryGetValue(inks[0], out Entry? cached) && cached.Matches(inks, strokes)) return cached.Merged;

            double left = inks.Min(ink => ink.Layout!.XHalfInches!.Value);
            double top = inks.Min(ink => ink.Layout!.YHalfInches!.Value);
            var merged = new OneNoteInk {
                Layout = new OneNoteLayout { XHalfInches = left, YHalfInches = top },
                Author = inks.Select(ink => ink.Author).FirstOrDefault(author => author != null)
            };
            foreach (OneNoteInk ink in inks) {
                foreach (OneNoteTag tag in ink.Tags) merged.AddTag(tag);
                foreach (OneNoteOpaqueProperty property in ink.UnknownProperties) merged.UnknownPropertyList.Add(property);
                OfficeTransform offset = OfficeTransform.Translate(ink.Layout!.XHalfInches!.Value - left, ink.Layout.YHalfInches!.Value - top);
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
    }

    private sealed class Entry {
        private readonly OneNoteInk[] _inks;
        private readonly OfficeInkStroke[] _strokes;
        private readonly OfficeInkStroke[] _snapshots;
        private readonly (double X, double Y)[] _offsets;
        private readonly int[] _metadataCounts;

        internal Entry(OneNoteInk[] inks, OfficeInkStroke[] strokes, OneNoteInk merged) {
            _inks = inks;
            _strokes = strokes;
            _snapshots = strokes.Select(stroke => stroke.Clone()).ToArray();
            _offsets = Offsets(inks);
            _metadataCounts = MetadataCounts(inks);
            Merged = merged;
        }

        private static (double X, double Y)[] Offsets(OneNoteInk[] inks) =>
            inks.Select(ink => (ink.Layout!.XHalfInches!.Value, ink.Layout.YHalfInches!.Value)).ToArray();

        private static int[] MetadataCounts(OneNoteInk[] inks) =>
            inks.SelectMany(ink => new[] { ink.Tags.Count, ink.UnknownProperties.Count }).ToArray();

        internal OneNoteInk Merged { get; }

        internal bool Matches(OneNoteInk[] inks, OfficeInkStroke[] strokes) {
            if (inks.Length != _inks.Length || strokes.Length != _strokes.Length) return false;
            for (int index = 0; index < inks.Length; index++) {
                if (!ReferenceEquals(inks[index], _inks[index])) return false;
            }
            for (int index = 0; index < strokes.Length; index++) {
                if (!ReferenceEquals(strokes[index], _strokes[index]) || !SameState(strokes[index], _snapshots[index])) return false;
            }
            if (!ReferenceEquals(Merged.Author, inks.Select(ink => ink.Author).FirstOrDefault(author => author != null))) return false;
            return Offsets(inks).SequenceEqual(_offsets) && MetadataCounts(inks).SequenceEqual(_metadataCounts);
        }

        private static bool SameState(OfficeInkStroke current, OfficeInkStroke snapshot) =>
            current.Color.Equals(snapshot.Color) &&
            current.Width.Equals(snapshot.Width) &&
            current.Height.Equals(snapshot.Height) &&
            current.Opacity.Equals(snapshot.Opacity) &&
            current.TipShape == snapshot.TipShape &&
            current.Bias == snapshot.Bias &&
            current.FitToCurve == snapshot.FitToCurve &&
            current.IgnorePressure == snapshot.IgnorePressure &&
            current.IsHighlighter == snapshot.IsHighlighter &&
            Nullable.Equals(current.Transform, snapshot.Transform) &&
            current.LanguageId == snapshot.LanguageId &&
            string.Equals(current.RecognizedText, snapshot.RecognizedText, StringComparison.Ordinal) &&
            (ReferenceEquals(current.RecognitionAlternatives, snapshot.RecognitionAlternatives) ||
                current.RecognitionAlternatives.SequenceEqual(snapshot.RecognitionAlternatives, StringComparer.Ordinal)) &&
            current.Points.SequenceEqual(snapshot.Points);
    }
}
