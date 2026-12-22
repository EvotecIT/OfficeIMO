using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Adf;

/// <summary>Checks mutable node graphs before any recursive serializer, validator, or projection walks them.</summary>
internal static class AdfGraphSafety {
    internal static AdfValidationIssue? Inspect(AdfDocument document, AdfProcessingOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new AdfProcessingOptions();
        options.Check();
        CancellationToken cancellationToken = options.CancellationToken;
        var frames = new Frame[8];
        frames[0] = new Frame(null, document.ContentItems);
        int depth = 1;
        long count = 0;
        long text = JsonTextLength(document.ExtensionItems, options);
        if (text > options.MaxTextCharacters) return Error("ADF_TEXT_LIMIT_EXCEEDED", "$", "ADF operation exceeded MaxTextCharacters.");
        while (depth > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            ref Frame frame = ref frames[depth - 1];
            if (frame.Index >= frame.Children.Count) {
                depth--;
                continue;
            }
            AdfNode? node = frame.Children[frame.Index++];
            if (node == null) return Error("ADF_NULL_NODE", Path(frames, depth), "ADF content cannot contain null nodes.");
            if (depth > options.MaxDepth) return Error("ADF_CONTENT_DEPTH_EXCEEDED", Path(frames, depth), "ADF operation exceeded MaxDepth.");
            IReadOnlyList<AdfNode> children = node.ContentItems;
            // An ancestor has children, and MaxDepth bounds how many ancestors there are to compare.
            if (children.Count > 0 && IsAncestor(frames, depth, node)) return Error("ADF_CYCLIC_CONTENT", Path(frames, depth), "ADF content cannot refer to an ancestor node.");
            IReadOnlyList<AdfMark> marks = node.MarkItems;
            if (++count > options.MaxNodes || count + marks.Count > options.MaxNodes)
                return Error("ADF_NODE_LIMIT_EXCEEDED", Path(frames, depth), "ADF operation exceeded MaxNodes.");
            count += marks.Count;
            text += node.Text?.Length ?? 0;
            text += JsonTextLength(node.AttributeItems, options) + JsonTextLength(node.ExtensionItems, options);
            for (int mark = 0; mark < marks.Count; mark++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (marks[mark] == null) return Error("ADF_NULL_MARK", Path(frames, depth) + ".marks[" + mark + "]", "ADF marks cannot contain null values.");
                text += JsonTextLength(marks[mark].AttributeItems, options) + JsonTextLength(marks[mark].ExtensionItems, options);
            }
            if (text > options.MaxTextCharacters) return Error("ADF_TEXT_LIMIT_EXCEEDED", Path(frames, depth), "ADF operation exceeded MaxTextCharacters.");
            if (children.Count == 0) continue;
            if (depth == frames.Length) Array.Resize(ref frames, depth * 2);
            frames[depth++] = new Frame(node, children);
        }
        return null;
    }

    private static bool IsAncestor(Frame[] frames, int depth, AdfNode node) {
        for (int i = 1; i < depth; i++) {
            if (ReferenceEquals(frames[i].Owner, node)) return true;
        }
        return false;
    }

    // The node each open frame visited last, from the root down.
    private static string Path(Frame[] frames, int depth) {
        var path = new StringBuilder("$");
        for (int i = 0; i < depth; i++) path.Append(".content[").Append(frames[i].Index - 1).Append(']');
        return path.ToString();
    }

    internal static void EnsureSafe(AdfDocument document, AdfProcessingOptions? options = null) {
        AdfValidationIssue? issue = Inspect(document, options);
        if (issue == null) return;
        string message = issue.Code + " at " + issue.Path + ": " + issue.Message;
        options ??= new AdfProcessingOptions();
        throw issue.Code switch {
            "ADF_TEXT_LIMIT_EXCEEDED" => AdfGraphGuard.Limit(nameof(options.MaxTextCharacters), options.MaxTextCharacters, message),
            "ADF_CONTENT_DEPTH_EXCEEDED" => AdfGraphGuard.Limit(nameof(options.MaxDepth), options.MaxDepth, message),
            "ADF_NODE_LIMIT_EXCEEDED" => AdfGraphGuard.Limit(nameof(options.MaxNodes), options.MaxNodes, message),
            _ => new InvalidDataException(message)
        };
    }

    private static long JsonTextLength(AdfJsonProperties values, AdfProcessingOptions options) {
        long length = 0;
        foreach (KeyValuePair<string, JsonElement> value in values) AddTextLength(value.Value, options, ref length);
        return length;
    }

    // Counts string values in the element, and stops once the total is over the limit.
    private static void AddTextLength(JsonElement value, AdfProcessingOptions options, ref long length) {
        options.CancellationToken.ThrowIfCancellationRequested();
        if (value.ValueKind == JsonValueKind.String) length += TextLength(value);
        if (value.ValueKind is not (JsonValueKind.Object or JsonValueKind.Array)) return;
        var pending = new Stack<JsonElement>();
        pending.Push(value);
        while (pending.Count > 0 && length <= options.MaxTextCharacters) {
            options.CancellationToken.ThrowIfCancellationRequested();
            JsonElement current = pending.Pop();
            if (current.ValueKind == JsonValueKind.String) length += TextLength(current);
            else if (current.ValueKind == JsonValueKind.Object) foreach (JsonProperty property in current.EnumerateObject()) pending.Push(property.Value);
            else if (current.ValueKind == JsonValueKind.Array) foreach (JsonElement item in current.EnumerateArray()) pending.Push(item);
        }
    }

    private static int TextLength(JsonElement value) {
#if NET
        ReadOnlySpan<byte> quoted = JsonMarshal.GetRawUtf8Value(value);
        if (quoted.IndexOf((byte)'\\') < 0) return Encoding.UTF8.GetCharCount(quoted) - 2;
#endif
        return value.GetString()?.Length ?? 0;
    }
    private static AdfValidationIssue Error(string code, string path, string message) => new AdfValidationIssue(code, path, message, OfficeDiagnosticSeverity.Error, isGraphSafetyFailure: true);
    private struct Frame {
        internal Frame(AdfNode? owner, IReadOnlyList<AdfNode> children) {
            Owner = owner;
            Children = children;
            Index = 0;
        }

        internal readonly AdfNode? Owner;
        internal readonly IReadOnlyList<AdfNode> Children;
        internal int Index;
    }
}
