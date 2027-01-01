namespace OfficeIMO.PowerPoint;

/// <summary>Evaluates paragraph markers in one text body for shared drawing and export consumers.</summary>
internal sealed class PowerPointParagraphNumberingState {
    private readonly Dictionary<int, (int Number, int? StartAt, PowerPointNumberingScheme? Scheme)> _numbers = new();

    internal string? CreateMarker(PowerPointParagraph paragraph) => CreateMarker(paragraph.BulletCharacter,
        paragraph.IsNumbered, paragraph.Level ?? 0, paragraph.NumberingStartAt, paragraph.NumberingScheme);

    internal string? CreateMarker(PowerPointEffectiveParagraphStyle style) => CreateMarker(style.BulletCharacter,
        style.IsNumbered, style.Level, style.NumberingStartAt, style.NumberingScheme);

    /// <summary>The number of the last item at a level.</summary>
    internal int LastNumber(int level) => _numbers.TryGetValue(level, out var last) ? last.Number : 0;

    private string? CreateMarker(string? bullet, bool numbered, int level, int? startAt, PowerPointNumberingScheme? scheme) {
        if (!string.IsNullOrEmpty(bullet) || !numbered) {
            // The same start value after another paragraph starts the list again.
            foreach (int ended in _numbers.Keys.Where(item => item >= level).ToArray())
                _numbers[ended] = (_numbers[ended].Number, null, null);
            return string.IsNullOrEmpty(bullet) ? null : bullet + " ";
        }
        // A parent item starts a new child sequence, including after an explicit
        // child restart. Sibling and lower-level items preserve their parents.
        foreach (int deeper in _numbers.Keys.Where(item => item > level).ToArray())
            _numbers.Remove(deeper);
        return PowerPointNumberingFormatter.FormatMarker(Next(_numbers, level, startAt, scheme), scheme) + " ";
    }

    /// <summary>Counts one item. PowerPoint repeats the start value of a list on every item, so the same value continues the list.</summary>
    internal static int Next(IDictionary<int, (int Number, int? StartAt, PowerPointNumberingScheme? Scheme)> numbers, int level, int? startAt, PowerPointNumberingScheme? scheme) {
        bool known = numbers.TryGetValue(level, out var previous);
        int current = startAt is { } start && !(known && previous.StartAt == start && previous.Scheme == scheme) ? start
            : known ? checked(previous.Number + 1) : 1;
        numbers[level] = (current, startAt, scheme);
        return current;
    }
}
