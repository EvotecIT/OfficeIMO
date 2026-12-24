using System.Text.RegularExpressions;
using System.Text;

namespace OfficeIMO.Markdown;

public static partial class MarkdownInputNormalizer {
    private static string ApplyRegexOutsideFencedCodeBlocks(
        string input,
        Regex regex,
        MatchEvaluator evaluator) {
        if (string.IsNullOrEmpty(input)) {
            return input ?? string.Empty;
        }

        var output = new StringBuilder(input.Length);
        var outsideSegment = new StringBuilder();
        var inFence = false;
        char fenceMarker = '\0';
        var fenceRunLength = 0;

        var index = 0;
        while (index < input.Length) {
            var lineStart = index;
            while (index < input.Length && input[index] != '\r' && input[index] != '\n') {
                index++;
            }

            var lineEnd = index;
            if (index < input.Length && input[index] == '\r') {
                index++;
                if (index < input.Length && input[index] == '\n') {
                    index++;
                }
            } else if (index < input.Length && input[index] == '\n') {
                index++;
            }

            var line = input.Substring(lineStart, lineEnd - lineStart);
            var lineWithNewline = input.Substring(lineStart, index - lineStart);

            if (MarkdownFence.TryReadContainerAwareFenceRun(line, out _, out var runMarker, out var runLength, out var runSuffix)) {
                if (!inFence) {
                    FlushOutsideSegment(output, outsideSegment, regex, evaluator);
                    inFence = true;
                    fenceMarker = runMarker;
                    fenceRunLength = runLength;
                    output.Append(lineWithNewline);
                    continue;
                }

                if (runMarker == fenceMarker && runLength >= fenceRunLength && string.IsNullOrWhiteSpace(runSuffix)) {
                    inFence = false;
                    fenceMarker = '\0';
                    fenceRunLength = 0;
                    output.Append(lineWithNewline);
                    continue;
                }
            }

            if (inFence) {
                output.Append(lineWithNewline);
            } else {
                outsideSegment.Append(lineWithNewline);
            }
        }

        FlushOutsideSegment(output, outsideSegment, regex, evaluator);
        return output.ToString();
    }

    private static string ApplyTransformOutsideFencedCodeBlocks(string input, Func<string, string> transformer) {
        return MarkdownFence.ApplyTransformOutsideFencedCodeBlocks(input, transformer);
    }

    private static void FlushOutsideSegment(
        StringBuilder output,
        StringBuilder outsideSegment,
        Regex regex,
        MatchEvaluator evaluator) {
        if (outsideSegment.Length == 0) {
            return;
        }

        var segment = outsideSegment.ToString();
        output.Append(regex.Replace(segment, evaluator));
        outsideSegment.Clear();
    }

    private static void FlushOutsideSegment(
        StringBuilder output,
        StringBuilder outsideSegment,
        Func<string, string> transformer) {
        if (outsideSegment.Length == 0) {
            return;
        }

        output.Append(transformer(outsideSegment.ToString()));
        outsideSegment.Clear();
    }
}
