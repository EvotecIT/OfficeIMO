namespace OfficeIMO.Pdf;

/// <summary>
/// Shortens finished page content without changing what it paints. Every painted shape carries its own graphics
/// state scope and artifact marker, so a run of table borders repeats the same colour and line width for each line.
/// Neighbouring scopes that start with the same state become one scope, and neighbouring layout artifacts one artifact.
/// </summary>
internal static class PdfPageContentCompactor {
    internal const string LayoutArtifactBegin = "/Artifact << /Type /Layout >> BDC\n";

    private static readonly byte[] SaveLine = Encoding.ASCII.GetBytes("q\n");
    private static readonly byte[] ArtifactLine = Encoding.ASCII.GetBytes(LayoutArtifactBegin);
    private static readonly byte[] ArtifactBoundary = Encoding.ASCII.GetBytes("EMC\n" + LayoutArtifactBegin);

    private enum LineKind { Other, Save, Restore, State, Path, BeginMarked, EndMarked }

    /// <summary>Compacts <paramref name="content"/> in place and returns the length that is still used.</summary>
    internal static int Compact(byte[] content) => Compact(content, content.Length);

    /// <summary>Compacts the first <paramref name="length"/> bytes in place and returns the length that is still used.</summary>
    internal static int Compact(byte[] content, int length) {
        int written = 0, pending = 0, position = 0;
        // Leading state lines of the innermost open scope, while that scope holds nothing but state and then paths.
        int stateStart = -1, stateLength = 0;
        bool painted = false;
        var layoutArtifacts = new Stack<bool>();

        while (position < length) {
            int next = LineEnd(content, length, position);
            LineKind kind = Classify(content, position, next);
            int skipTo = -1;
            switch (kind) {
                case LineKind.Save:
                    stateStart = next;
                    stateLength = 0;
                    painted = false;
                    break;
                case LineKind.State:
                    if (stateStart >= 0 && !painted) stateLength += next - position;
                    else stateStart = -1;
                    break;
                case LineKind.Path:
                    painted = true;
                    break;
                case LineKind.Restore:
                    if (stateStart >= 0 && painted) {
                        int candidate = next;
                        if (layoutArtifacts.Count > 0 && layoutArtifacts.Peek() && StartsWith(content, length, candidate, ArtifactBoundary)) candidate += ArtifactBoundary.Length;
                        if (StartsWith(content, length, candidate, SaveLine) && RepeatsState(content, length, stateStart, stateLength, candidate + SaveLine.Length)) {
                            skipTo = candidate + SaveLine.Length + stateLength;
                            break;
                        }
                    }
                    stateStart = -1;
                    break;
                case LineKind.BeginMarked:
                    layoutArtifacts.Push(next - position == ArtifactLine.Length && StartsWith(content, length, position, ArtifactLine));
                    stateStart = -1;
                    break;
                case LineKind.EndMarked:
                    if (layoutArtifacts.Count > 0) {
                        if (layoutArtifacts.Peek() && StartsWith(content, length, position, ArtifactBoundary)) skipTo = position + ArtifactBoundary.Length;
                        else layoutArtifacts.Pop();
                    }
                    stateStart = -1;
                    break;
                default:
                    stateStart = -1;
                    break;
            }

            if (skipTo < 0) {
                position = next;
                continue;
            }

            int count = position - pending;
            if (written != pending) {
                Buffer.BlockCopy(content, pending, content, written, count);
                if (stateStart >= pending) stateStart -= pending - written;
            }
            written += count;
            pending = position = skipTo;
        }

        if (written == pending) return length;
        Buffer.BlockCopy(content, pending, content, written, length - pending);
        return written + length - pending;
    }

    private static bool RepeatsState(byte[] content, int length, int stateStart, int stateLength, int position) {
        if (position + stateLength >= length) return false;
        for (int index = 0; index < stateLength; index++) {
            if (content[stateStart + index] != content[position + index]) return false;
        }
        position += stateLength;
        return Classify(content, position, LineEnd(content, length, position)) == LineKind.Path;
    }

    private static int LineEnd(byte[] content, int length, int position) {
        int end = Array.IndexOf(content, (byte)'\n', position, length - position);
        return end < 0 ? length : end + 1;
    }

    private static bool StartsWith(byte[] content, int length, int position, byte[] expected) {
        if (position + expected.Length > length) return false;
        for (int index = 0; index < expected.Length; index++) {
            if (content[position + index] != expected[index]) return false;
        }
        return true;
    }

    // The writer ends each line with its last operator, so that operator decides what the line may change.
    private static LineKind Classify(byte[] content, int start, int next) {
        int end = next;
        if (end > start && content[end - 1] == '\n') end--;
        int length = end - start;
        if (length == 1) {
            if (content[start] == 'q') return LineKind.Save;
            if (content[start] == 'Q') return LineKind.Restore;
        }
        int token = end;
        while (token > start && end - token < 4 && content[token - 1] != ' ') token--;
        int first = token < end ? content[token] : 0;
        switch (end - token) {
            case 1:
                if (first is 'w' or 'J' or 'j' or 'M' or 'd' or 'g' or 'G') return LineKind.State;
                return first is 'm' or 'l' or 'c' or 'h' or 'f' or 'S' or 'B' && !ContainsClip(content, start, end) ? LineKind.Path : LineKind.Other;
            case 2:
                int second = content[token + 1];
                if (first is 'r' or 'R' && second is 'g' or 'G' || first == 'g' && second == 's' || first == 'c' && second == 'm') return LineKind.State;
                return (first == 'r' && second == 'e' || first is 'f' or 'B' && second == '*') && !ContainsClip(content, start, end) ? LineKind.Path : LineKind.Other;
            case 3:
                if (first == 'E' && content[token + 1] == 'M' && content[token + 2] == 'C' && length == 3) return LineKind.EndMarked;
                return first == 'B' && content[token + 1] is (byte)'D' or (byte)'M' && content[token + 2] == 'C' ? LineKind.BeginMarked : LineKind.Other;
            default:
                return LineKind.Other;
        }
    }

    private static bool ContainsClip(byte[] content, int start, int end) => Array.IndexOf(content, (byte)'W', start, end - start) >= 0;
}
