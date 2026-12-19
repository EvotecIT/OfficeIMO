namespace OfficeIMO.PowerPoint;

/// <summary>Evaluates paragraph markers in one text body for shared drawing and export consumers.</summary>
internal sealed class PowerPointParagraphNumberingState {
    private readonly Dictionary<int, int> _numbers = new();

    internal string? CreateMarker(PowerPointParagraph paragraph) => CreateMarker(paragraph.BulletCharacter,
        paragraph.IsNumbered, paragraph.Level ?? 0, paragraph.NumberingStartAt, paragraph.NumberingScheme);

    internal string? CreateMarker(PowerPointEffectiveParagraphStyle style) => CreateMarker(style.BulletCharacter,
        style.IsNumbered, style.Level, style.NumberingStartAt, style.NumberingScheme);

    private string? CreateMarker(string? bullet, bool numbered, int level, int? startAt, PowerPointNumberingScheme? scheme) {
        if (!string.IsNullOrEmpty(bullet)) return bullet + " ";
        if (!numbered) return null;
        // A parent item starts a new child sequence, including after an explicit
        // child restart. Sibling and lower-level items preserve their parents.
        foreach (int deeper in _numbers.Keys.Where(item => item > level).ToArray())
            _numbers.Remove(deeper);
        int current = startAt
            ?? (_numbers.TryGetValue(level, out int previous) ? checked(previous + 1) : 1);
        _numbers[level] = current;
        return PowerPointNumberingFormatter.FormatMarker(current, scheme) + " ";
    }
}
