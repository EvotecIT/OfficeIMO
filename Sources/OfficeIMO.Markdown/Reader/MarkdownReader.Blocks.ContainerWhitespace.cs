namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    /// <summary>Expands only padding after a container marker, retaining its original tab stops.</summary>
    /// <remarks>Tabs inside the content remain literal; stripping container padding happens afterwards.</remarks>
    private static string ExpandWhitespaceAfterContainerMarker(string line, int markerEnd) {
        int lastTab = line.LastIndexOf('\t');
        if (lastTab < markerEnd) {
            return line;
        }

        StringBuilder? expanded = null;
        int position = markerEnd;
        int column = markerEnd;
        while (true) {
            int end = position;
            int endColumn = column;
            bool expandsTab = false;
            // One padding column and four code-indent columns are structural. Tabs after them are code payload.
            int structuralEndColumn = column + 5;
            while (end < line.Length && endColumn < structuralEndColumn && (line[end] == ' ' || line[end] == '\t')) {
                expandsTab |= line[end] == '\t';
                endColumn += line[end] == '\t' ? 4 - endColumn % 4 : 1;
                end++;
            }

            if (expandsTab) {
                expanded ??= new StringBuilder(line.Length + 8).Append(line, 0, position);
                expanded.Append(' ', endColumn - column);
            } else {
                expanded?.Append(line, position, end - position);
            }

            position = end;
            column = endColumn;
            // Tabs after a nested quote marker count from the start of this line too.
            if (column >= structuralEndColumn || position >= lastTab || line[position] != '>') {
                break;
            }

            expanded?.Append('>');
            position++;
            column++;
        }

        return expanded == null ? line : expanded.Append(line, position, line.Length - position).ToString();
    }
}
