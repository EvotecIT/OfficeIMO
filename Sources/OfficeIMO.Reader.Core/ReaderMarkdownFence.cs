namespace OfficeIMO.Reader;

/// <summary>Follows the lines of a Markdown document and tells which of them belong to a fenced code block.</summary>
internal struct ReaderMarkdownFence {
    private char _mark;
    private int _length;

    /// <summary>Whether the next line of the document is code or the fence around it. Every line has to be passed in order.</summary>
    internal bool Contains(string line) {
        bool open = _length > 0;
        int start = SkipContainers(line, includeListMarkers: !open);
        int end = start;
        while (end < line.Length && line[end] == (open ? _mark : line[start]) && line[end] is '`' or '~') end++;
        int length = end - start;
        if (open) {
            if (length >= _length && string.IsNullOrWhiteSpace(line.Substring(end))) _length = 0;
            return true;
        }
        // Backticks after the opening ones make it code inside a line.
        if (length < 3 || line[start] == '`' && line.IndexOf('`', end) >= 0) return false;
        _mark = line[start];
        _length = length;
        return true;
    }

    // Code can be in a quote or a list item, whose marks come before the fence.
    private static int SkipContainers(string line, bool includeListMarkers) {
        int index = 0;
        while (index < line.Length) {
            if (char.IsWhiteSpace(line[index]) || line[index] == '>') {
                index++;
                continue;
            }
            if (!includeListMarkers) break;
            int marker = index;
            while (marker < line.Length && line[marker] is >= '0' and <= '9') marker++;
            bool isMarker = marker < line.Length && (marker > index ? line[marker] is '.' or ')' : line[marker] is '-' or '*' or '+');
            if (!isMarker || marker + 1 >= line.Length || line[marker + 1] != ' ') break;
            index = marker + 1;
        }
        return index;
    }
}
