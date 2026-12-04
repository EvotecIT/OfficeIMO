using System.Globalization;

namespace OfficeIMO.Reader.Word;

internal sealed class WordHeadingHierarchy {
    private readonly List<(int Level, string Text)> _headings = new();

    internal string? Path { get; private set; }

    internal void Enter(int level, string text) {
        while (_headings.Count > 0 && _headings[_headings.Count - 1].Level >= level)
            _headings.RemoveAt(_headings.Count - 1);
        _headings.Add((level, string.IsNullOrWhiteSpace(text) ? "Heading " + level.ToString(CultureInfo.InvariantCulture) : text));
        Path = ReaderHeadingPath.Combine(_headings.Select(static heading => heading.Text));
    }
}
