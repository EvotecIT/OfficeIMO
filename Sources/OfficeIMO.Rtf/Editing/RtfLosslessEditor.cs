using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

/// <summary>
/// Applies targeted edits to an RTF syntax tree while preserving untouched raw RTF.
/// </summary>
public sealed partial class RtfLosslessEditor {
    private RtfSyntaxTree _syntaxTree;

    /// <summary>
    /// Creates a lossless editor from an RTF syntax tree.
    /// </summary>
    public RtfLosslessEditor(RtfSyntaxTree syntaxTree) {
        _syntaxTree = syntaxTree ?? throw new ArgumentNullException(nameof(syntaxTree));
    }

    /// <summary>Current edited syntax tree.</summary>
    public RtfSyntaxTree SyntaxTree => _syntaxTree;

    private static RtfText CreateEncodedText(int position, string text, string rawText) =>
        new RtfText(position, text, rawText, text.Any(character => character > 127) && rawText.Contains(@"\u") ? 1 : (int?)null);

    /// <summary>
    /// Replaces visible text contained inside individual text nodes and returns how many matches were replaced.
    /// </summary>
    /// <param name="text">The text to find, or a regular expression when <paramref name="options"/> selects one.</param>
    /// <param name="replacement">The text that replaces each match. A regular-expression replacement may refer to captured groups, such as <c>$1</c>.</param>
    /// <param name="options">Case, whole-word and match-mode settings, or null for literal ordinal case-insensitive matching.</param>
    public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(replacement);
        if (text.Length == 0) throw new ArgumentException("Text to replace cannot be empty.", nameof(text));
        bool regularExpression = OfficeTextSearch.IsRegularExpression(options);
        if (regularExpression) OfficeTextSearch.CreateRegex(text, options);
        StringComparison comparison = OfficeTextSearch.GetComparison(options);

        int replacements = 0;
        RtfGroup root = RewriteGroup(_syntaxTree.Root, skipTextReplacement: false, node => {
            if (node is not RtfText textNode || (!regularExpression && textNode.Text.IndexOf(text, comparison) < 0)) {
                return node;
            }

            int before = replacements;
            string replaced = OfficeTextSearch.Replace(textNode.Text, text, replacement, options, ref replacements);
            if (replacements == before) return node;
            return CreateEncodedText(textNode.Position, replaced, RtfTextEncoding.EncodeText(replaced));
        });

        if (replacements > 0) {
            _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
        }

        return replacements;
    }

    /// <summary>
    /// Adds, replaces, or removes a root document variable while preserving the rest of the RTF stream.
    /// Pass <c>null</c> for <paramref name="value"/> to remove all variables with the supplied name.
    /// </summary>
    public void SetDocumentVariable(string name, string? value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        RtfGroup root = SetDocumentVariable(_syntaxTree.Root, name, value);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds or replaces a custom document property in the root <c>userprops</c> destination while preserving the rest of the RTF stream.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetUserProperty(RtfUserProperty property) {
        ArgumentNullException.ThrowIfNull(property);

        RtfGroup root = SetUserPropertyInRoot(_syntaxTree.Root, property);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds or replaces a text custom document property in the root <c>userprops</c> destination.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetUserProperty(string name, string value) {
        SetUserProperty(RtfUserProperty.Text(name, value));
    }

    /// <summary>
    /// Removes all custom document properties with the supplied name while preserving the rest of the RTF stream.
    /// </summary>
    public void RemoveUserProperty(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        RtfGroup root = RemoveUserPropertyFromRoot(_syntaxTree.Root, name);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Appends a plain RTF paragraph at the end of the root document group while preserving existing syntax.
    /// </summary>
    public void AppendParagraph(string text) {
        ArgumentNullException.ThrowIfNull(text);

        var children = new List<RtfNode>(_syntaxTree.Root.Children) {
            new RtfControlWord(0, "pard", null, hasParameter: false, rawText: @"\pard "),
            CreateEncodedText(0, text, RtfTextEncoding.EncodeText(text)),
            new RtfControlWord(0, "par", null, hasParameter: false, rawText: @"\par")
        };

        _syntaxTree = new RtfSyntaxTree(new RtfGroup(_syntaxTree.Root.Position, children), _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Serializes the edited syntax tree without semantic normalization.
    /// </summary>
    public string ToRtf() => _syntaxTree.ToRtf();

    /// <summary>Returns the edited syntax tree as source-preserving bytes, without semantic normalization.</summary>
    /// <param name="options">Output limits and report delivery, or null for the defaults. Encoding and writer settings do not apply.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public byte[] ToBytes(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.Check(Encode(), effective);
    }

    /// <summary>Saves the edited syntax tree to a file, without semantic normalization.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">File conflict, output limits and report delivery, or null for the defaults. Encoding and writer settings do not apply.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public OfficeConversionReport Save(string path, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToPath("RTF", path, effective, 1, _ => Encode(), cancellationToken);
    }

    /// <summary>Saves the edited syntax tree to a stream, which stays open, without semantic normalization.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Output limits and report delivery, or null for the defaults. Encoding and writer settings do not apply.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public OfficeConversionReport Save(Stream stream, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToStream("RTF", stream, effective, 1, _ => Encode(), cancellationToken);
    }

    /// <summary>Asynchronously saves the edited syntax tree to a file; see <see cref="Save(string, RtfSaveOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">File conflict, output limits and report delivery, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public Task<OfficeConversionReport> SaveAsync(string path, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToPathAsync("RTF", path, effective, 1, _ => Encode(), cancellationToken);
    }

    /// <summary>Asynchronously saves the edited syntax tree to a stream; see <see cref="Save(Stream, RtfSaveOptions?, CancellationToken)"/>.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Output limits and report delivery, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RtfSaveOptions effective = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToStreamAsync("RTF", stream, effective, 1, _ => Encode(), cancellationToken);
    }

    private byte[] Encode() => RtfBytePreservingEncoding.ToBytes(ToRtf());

    /// <summary>
    /// Reads the edited syntax tree into a fresh semantic document.
    /// </summary>
    /// <param name="options">Reader settings and limits, or null for the untrusted-input defaults.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public RtfDocument ToDocument(RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        RtfDocument.Parse(ToRtf(), options, cancellationToken);

    private static RtfGroup RewriteGroup(RtfGroup group, bool skipTextReplacement, Func<RtfNode, RtfNode> rewriteNode) {
        bool childSkip = skipTextReplacement || ShouldSkipTextReplacement(group);
        var children = new List<RtfNode>(group.Children.Count);
        bool changed = false;

        foreach (RtfNode child in group.Children) {
            RtfNode rewritten = child;
            if (child is RtfGroup childGroup) {
                rewritten = RewriteGroup(childGroup, childSkip, rewriteNode);
            } else if (!childSkip) {
                rewritten = rewriteNode(child);
            }

            changed |= !ReferenceEquals(child, rewritten);
            children.Add(rewritten);
        }

        return changed ? new RtfGroup(group.Position, children) : group;
    }

    private static bool ShouldSkipTextReplacement(RtfGroup group) {
        if (RtfDestinationRegistry.IsIgnorableDestinationGroup(group)) {
            return true;
        }

        string? destination = group.Destination;
        return RtfDestinationRegistry.ShouldSkipTextReplacement(destination);
    }

    private static RtfGroup SetUserPropertyInRoot(RtfGroup root, RtfUserProperty property) {
        var children = new List<RtfNode>(root.Children);
        int userPropertiesIndex = children.FindIndex(node => node is RtfGroup group && group.Destination == "userprops");
        if (userPropertiesIndex >= 0) {
            children[userPropertiesIndex] = SetUserProperty((RtfGroup)children[userPropertiesIndex], property);
        } else {
            children.Insert(GetUserPropertiesInsertIndex(children), CreateUserPropertiesGroup(property));
        }

        return new RtfGroup(root.Position, children);
    }

    private static RtfGroup RemoveUserPropertyFromRoot(RtfGroup root, string name) {
        var children = new List<RtfNode>(root.Children);
        int userPropertiesIndex = children.FindIndex(node => node is RtfGroup group && group.Destination == "userprops");
        if (userPropertiesIndex < 0) {
            return root;
        }

        RtfGroup? updatedUserProperties = RemoveUserProperty((RtfGroup)children[userPropertiesIndex], name);
        if (updatedUserProperties == null) {
            children.RemoveAt(userPropertiesIndex);
        } else {
            children[userPropertiesIndex] = updatedUserProperties;
        }

        return new RtfGroup(root.Position, children);
    }

    private static RtfGroup SetUserProperty(RtfGroup userPropertiesGroup, RtfUserProperty property) {
        var children = new List<RtfNode>(userPropertiesGroup.Children);
        List<UserPropertyRange> ranges = GetUserPropertyRanges(children);
        bool replaced = false;

        for (int index = ranges.Count - 1; index >= 0; index--) {
            UserPropertyRange range = ranges[index];
            if (!string.Equals(range.Name, property.Name, StringComparison.Ordinal)) {
                continue;
            }

            if (replaced) {
                children.RemoveRange(range.StartIndex, range.Length);
            } else {
                children.RemoveRange(range.StartIndex, range.Length);
                children.InsertRange(range.StartIndex, CreateUserPropertyNodes(property));
                replaced = true;
            }
        }

        if (!replaced) {
            children.AddRange(CreateUserPropertyNodes(property));
        }

        return new RtfGroup(userPropertiesGroup.Position, children);
    }

    private static RtfGroup? RemoveUserProperty(RtfGroup userPropertiesGroup, string name) {
        var children = new List<RtfNode>(userPropertiesGroup.Children);
        List<UserPropertyRange> ranges = GetUserPropertyRanges(children);

        for (int index = ranges.Count - 1; index >= 0; index--) {
            UserPropertyRange range = ranges[index];
            if (string.Equals(range.Name, name, StringComparison.Ordinal)) {
                children.RemoveRange(range.StartIndex, range.Length);
            }
        }

        return children.Any(node => node is RtfGroup group && group.Destination == "propname")
            ? new RtfGroup(userPropertiesGroup.Position, children)
            : null;
    }

    private static RtfGroup SetDocumentVariable(RtfGroup root, string name, string? value) {
        var children = new List<RtfNode>(root.Children);
        bool replaced = false;

        for (int index = children.Count - 1; index >= 0; index--) {
            if (children[index] is not RtfGroup group || group.Destination != "docvar") {
                continue;
            }

            if (!DocumentVariableNameMatches(group, name)) {
                continue;
            }

            if (value == null || replaced) {
                children.RemoveAt(index);
            } else {
                children[index] = CreateDocumentVariableGroup(name, value);
                replaced = true;
            }
        }

        if (!replaced && value != null) {
            children.Insert(GetDocumentVariableInsertIndex(children), CreateDocumentVariableGroup(name, value));
        }

        return new RtfGroup(root.Position, children);
    }

    private static RtfGroup CreateDocumentVariableGroup(string name, string value) {
        return new RtfGroup(0, new RtfNode[] {
            new RtfControlSymbol(0, '*', null, hasParameter: false, rawText: @"\*"),
            new RtfControlWord(0, "docvar", null, hasParameter: false, rawText: @"\docvar "),
            CreatePlainGroup(name),
            CreatePlainGroup(value)
        });
    }

    private static RtfGroup CreatePlainGroup(string text) {
        return new RtfGroup(0, new RtfNode[] {
            CreateEncodedText(0, text, RtfTextEncoding.EncodeText(text))
        });
    }

    private static int GetInfoInsertIndex(List<RtfNode> children) {
        int index = 0;
        while (index < children.Count &&
               children[index] is RtfControlWord control &&
               RtfDestinationRegistry.IsHeaderControlBeforeInfo(control.Name)) {
            index++;
        }

        return index;
    }

    private static int GetDocumentVariableInsertIndex(List<RtfNode> children) {
        int insertIndex = -1;
        for (int index = 0; index < children.Count; index++) {
            if (children[index] is RtfGroup group &&
                (group.Destination == "docvar" || group.Destination == "userprops" || group.Destination == "info")) {
                insertIndex = index;
            }
        }

        return insertIndex >= 0 ? insertIndex + 1 : GetInfoInsertIndex(children);
    }

    private static int GetUserPropertiesInsertIndex(List<RtfNode> children) {
        int infoIndex = children.FindIndex(node => node is RtfGroup group && group.Destination == "info");
        if (infoIndex >= 0) {
            return infoIndex + 1;
        }

        int firstDocVarIndex = children.FindIndex(node => node is RtfGroup group && group.Destination == "docvar");
        return firstDocVarIndex >= 0 ? firstDocVarIndex : GetInfoInsertIndex(children);
    }

    private static RtfGroup CreateUserPropertiesGroup(RtfUserProperty property) {
        var children = new List<RtfNode> {
            new RtfControlSymbol(0, '*', null, hasParameter: false, rawText: @"\*"),
            new RtfControlWord(0, "userprops", null, hasParameter: false, rawText: @"\userprops")
        };
        children.AddRange(CreateUserPropertyNodes(property));
        return new RtfGroup(0, children);
    }

    private static IReadOnlyList<RtfNode> CreateUserPropertyNodes(RtfUserProperty property) {
        var nodes = new List<RtfNode> {
            new RtfGroup(0, new RtfNode[] {
                new RtfControlWord(0, "propname", null, hasParameter: false, rawText: @"\propname "),
                CreateEncodedText(0, property.Name, RtfTextEncoding.EncodeText(property.Name))
            })
        };

        if (property.TypeCode.HasValue) {
            nodes.Add(new RtfControlWord(
                0,
                "proptype",
                property.TypeCode.Value,
                hasParameter: true,
                rawText: @"\proptype" + property.TypeCode.Value.ToString(CultureInfo.InvariantCulture)));
        }

        AddUserPropertyValue(nodes, "staticval", property.StaticValue);
        AddUserPropertyValue(nodes, "linkval", property.LinkedValue);
        return nodes;
    }

    private static void AddUserPropertyValue(List<RtfNode> nodes, string destination, string? value) {
        if (string.IsNullOrEmpty(value)) {
            return;
        }

        nodes.Add(new RtfGroup(0, new RtfNode[] {
            new RtfControlWord(0, destination, null, hasParameter: false, rawText: "\\" + destination + " "),
            CreateEncodedText(0, value!, RtfTextEncoding.EncodeText(value!))
        }));
    }

    private static List<UserPropertyRange> GetUserPropertyRanges(IReadOnlyList<RtfNode> children) {
        var ranges = new List<UserPropertyRange>();
        int startIndex = -1;
        string? name = null;

        for (int index = 0; index < children.Count; index++) {
            if (children[index] is not RtfGroup group || group.Destination != "propname") {
                continue;
            }

            if (startIndex >= 0 && name != null) {
                ranges.Add(new UserPropertyRange(startIndex, index - startIndex, name));
            }

            startIndex = index;
            name = CollectPlainText(group).Trim();
        }

        if (startIndex >= 0 && name != null) {
            ranges.Add(new UserPropertyRange(startIndex, children.Count - startIndex, name));
        }

        return ranges;
    }

    private static bool DocumentVariableNameMatches(RtfGroup group, string name) {
        RtfGroup? nameGroup = group.Children
            .OfType<RtfGroup>()
            .FirstOrDefault();

        return nameGroup != null && string.Equals(CollectPlainText(nameGroup).Trim(), name, StringComparison.Ordinal);
    }

    private static string CollectPlainText(RtfGroup group) {
        var builder = new StringBuilder();
        var state = new DocumentVariableTextState();
        AppendPlainText(group, builder, state);
        return builder.ToString();
    }

    private static void AppendPlainText(RtfGroup group, StringBuilder builder, DocumentVariableTextState state) {
        foreach (RtfNode child in group.Children) {
            switch (child) {
                case RtfText text:
                    AppendWithSkip(text.Text, builder, state);
                    break;
                case RtfControlSymbol symbol:
                    AppendControlSymbolText(symbol, builder, state);
                    break;
                case RtfControlWord control when control.Name == "uc" && control.Parameter.HasValue && control.Parameter.Value >= 0:
                    state.UnicodeSkipCount = control.Parameter.Value;
                    break;
                case RtfControlWord control when control.Name == "u" && control.Parameter.HasValue:
                    AppendUnicodeValue(control.Parameter.Value, builder, state);
                    state.SkipCharacters = state.UnicodeSkipCount;
                    break;
                case RtfControlWord control when control.Name == "tab":
                    AppendWithSkip("\t", builder, state);
                    break;
                case RtfControlWord control when control.Name == "line" || control.Name == "par":
                    AppendWithSkip(Environment.NewLine, builder, state);
                    break;
                case RtfGroup childGroup:
                    AppendPlainText(childGroup, builder, state);
                    break;
            }
        }
    }

    private static void AppendControlSymbolText(RtfControlSymbol symbol, StringBuilder builder, DocumentVariableTextState state) {
        if (symbol.Symbol == '\'' && symbol.Parameter.HasValue) {
            AppendWithSkip(((char)symbol.Parameter.Value).ToString(), builder, state);
        } else if (symbol.Symbol == '\\' || symbol.Symbol == '{' || symbol.Symbol == '}') {
            AppendWithSkip(symbol.Symbol.ToString(), builder, state);
        } else if (symbol.Symbol == '~') {
            AppendWithSkip("\u00A0", builder, state);
        } else if (symbol.Symbol == '_') {
            AppendWithSkip("\u2011", builder, state);
        } else if (symbol.Symbol == '-') {
            AppendWithSkip("\u00AD", builder, state);
        } else if (symbol.IsParagraphBreak) {
            AppendWithSkip(Environment.NewLine, builder, state);
        }
    }

    private static void AppendUnicodeValue(int value, StringBuilder builder, DocumentVariableTextState state) {
        int codePoint = value < 0 ? value + 65536 : value;
        AppendWithSkip(char.ConvertFromUtf32(codePoint), builder, state);
    }

    private static void AppendWithSkip(string text, StringBuilder builder, DocumentVariableTextState state) {
        if (state.SkipCharacters <= 0) {
            builder.Append(text);
            return;
        }

        if (state.SkipCharacters >= text.Length) {
            state.SkipCharacters -= text.Length;
            return;
        }

        builder.Append(text, state.SkipCharacters, text.Length - state.SkipCharacters);
        state.SkipCharacters = 0;
    }

    private sealed class DocumentVariableTextState {
        internal int UnicodeSkipCount { get; set; } = 1;
        internal int SkipCharacters { get; set; }
    }

    private readonly struct UserPropertyRange {
        internal UserPropertyRange(int startIndex, int length, string name) {
            StartIndex = startIndex;
            Length = length;
            Name = name;
        }

        internal int StartIndex { get; }

        internal int Length { get; }

        internal string Name { get; }
    }

}
