using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// The two forms of a link: a <c>w:hyperlink</c> element, and a HYPERLINK field. A tracked change can't hold a
/// <c>w:hyperlink</c>, so Word writes a changed link as field runs and turns it back into an element when no change is left.
/// </summary>
internal static class WordHyperlinkField {
    private const string FieldName = "HYPERLINK";

    /// <summary>The field instruction that stands for <paramref name="hyperlink"/>, whose relationships are <paramref name="part"/>'s.</summary>
    internal static string Instruction(OfficeXmlNode hyperlink, WordPartView? part) {
        var instruction = new StringBuilder(FieldName);
        if (hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id && part?.RawTarget(id) is { Length: > 0 } target) {
            AppendArgument(instruction, target);
        }
        AppendSwitch('l', "anchor");
        AppendSwitch('t', "tgtFrame");
        AppendSwitch('o', "tooltip");
        AppendSwitch('s', "docLocation");
        if (ParseOnOff(hyperlink.Attribute(W, "history")) != true) instruction.Append(" \\h");
        return instruction.ToString();

        void AppendSwitch(char name, string attribute) {
            if (hyperlink.Attribute(W, attribute) is not { Length: > 0 } value) return;
            instruction.Append(" \\").Append(name);
            AppendArgument(instruction, value);
        }
    }

    private static void AppendArgument(StringBuilder instruction, string value) =>
        instruction.Append(" \"").Append(value.Replace("\\", "\\\\").Replace("\"", "\\\"")).Append('"');

    /// <summary>
    /// Turns the HYPERLINK field that starts at <paramref name="begin"/> back into a <c>w:hyperlink</c> element. A field
    /// that still holds a tracked change, goes on in another paragraph or wasn't written for a link stays a field.
    /// </summary>
    internal static void Restore(OfficeXmlNode begin, WordPartView part) {
        var fieldRuns = new List<OfficeXmlNode>();
        var result = new List<OfficeXmlNode>();
        var instruction = new StringBuilder();
        int depth = 0;
        bool inResult = false, ended = false;
        for (OfficeXmlNode node = begin; node.Exists && !ended; node = node.NextSibling) {
            if (IsRevision(node) || node.DescendantElements(excludeUnknownContent: true).Any(IsRevision)) return;
            bool mark = false, other = !node.Is(W, "r");
            foreach (OfficeXmlNode content in node.Is(W, "r") ? node.Children().ToList() : new List<OfficeXmlNode>()) {
                if (content.Is(W, "rPr")) continue;
                if (!content.Is(W, "fldChar")) {
                    if (!inResult && content.Is(W, "instrText")) instruction.Append(content.InnerText);
                    else other = true;
                    continue;
                }
                // The marks of a field inside the result belong to the result.
                string? kind = content.Attribute(W, "fldCharType");
                if (kind == "begin" && ++depth > 1 || kind == "end" && depth-- > 1 || kind == "separate" && depth > 1) {
                    if (!inResult) return;
                    other = true;
                    continue;
                }
                // A lock or a request to update belongs to a field someone made, which stays one.
                if (content.Attribute(W, "fldLock") != null || content.Attribute(W, "dirty") != null) return;
                mark = true;
                if (kind == "separate") inResult = true;
                ended = kind == "end";
            }
            if (mark && other) return;
            if (mark || !inResult && node.Is(W, "r")) {
                if (other) return;
                fieldRuns.Add(node);
            } else {
                result.Add(node);
            }
        }
        // A field someone typed starts with a space, and stays a field.
        if (!ended || !inResult || !instruction.ToString().StartsWith(FieldName, StringComparison.Ordinal) ||
            !TryReadInstruction(instruction.ToString(), out string? address, out Dictionary<char, string> switches)) return;

        OfficeXmlNode parent = begin.Parent;
        OfficeXmlNode hyperlink = parent.InsertBefore(parent.CreateElement(W, "hyperlink"), begin);
        if (address != null) hyperlink.SetAttribute(OfficeXmlNamespaces.Relationships, "id", RelationshipTo(part, address));
        SetAttribute('t', "tgtFrame");
        SetAttribute('o', "tooltip");
        SetAttribute('s', "docLocation");
        SetAttribute('l', "anchor");
        if (!switches.ContainsKey('h')) hyperlink.SetAttribute(W, "history", "1");
        foreach (OfficeXmlNode node in result) parent.Tree!.MoveWithLeadingMarkup(node.Node, hyperlink.Node, OfficeXmlTree.NoNode);
        foreach (OfficeXmlNode run in fieldRuns) run.RemoveKeepingLeadingMarkup();

        void SetAttribute(char name, string attribute) {
            if (switches.TryGetValue(name, out string? value)) hyperlink.SetAttribute(W, attribute, value);
        }
    }

    /// <summary>Whether <paramref name="run"/> starts a field, so it can be the start of a link written as one.</summary>
    internal static bool StartsField(OfficeXmlNode run) {
        foreach (OfficeXmlNode content in run.Children(W, "fldChar")) return content.Attribute(W, "fldCharType") == "begin";
        return false;
    }

    private static bool IsRevision(OfficeXmlNode node) =>
        node.NamespaceId == W && node.LocalName is "ins" or "del" or "moveFrom" or "moveTo" or "rPrChange";

    private static string RelationshipTo(WordPartView part, string address) {
        foreach (WordPartRelationship relationship in part.Relationships) {
            if (relationship.IsExternal && relationship.Type == WordPackageView.HyperlinkRelationshipType &&
                string.Equals(relationship.Target, address, StringComparison.Ordinal)) {
                return relationship.Id;
            }
        }
        return part.AddHyperlinkRelationship(address, isExternal: true);
    }

    /// <summary>The address and bookmark of a HYPERLINK instruction, or null for another field or a link without a target.</summary>
    internal static (string? Uri, string? Anchor)? ReadTarget(string? instruction) {
        if (instruction == null || instruction.IndexOf(FieldName, StringComparison.OrdinalIgnoreCase) < 0 ||
            !TryReadInstruction(instruction, out string? address, out Dictionary<char, string> switches, allowFormat: true)) return null;
        switches.TryGetValue('l', out string? anchor);
        return string.IsNullOrWhiteSpace(address) && string.IsNullOrWhiteSpace(anchor) ? null : (address, anchor);
    }

    /// <summary>Reads the targets of the complex fields that start in a paragraph, by the marker that starts each. Word keeps a
    /// link's instruction in the paragraph where the field starts.</summary>
    internal static void ReadTargets(OfficeXmlNode paragraph, Dictionary<OfficeXmlNode, (string? Uri, string? Anchor)?> targets) {
        var open = new Stack<(OfficeXmlNode Begin, StringBuilder? Instruction)>();
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
            if (node.Is(W, "fldChar")) {
                string? kind = node.Attribute(W, "fldCharType");
                if (kind == "begin") open.Push((node, new StringBuilder()));
                else if (kind is "separate" or "end" && open.Count > 0) {
                    (OfficeXmlNode begin, StringBuilder? instruction) = open.Pop();
                    if (instruction != null) targets[begin] = ReadTarget(instruction.ToString());
                    if (kind == "separate") open.Push((begin, null));
                }
            } else if (open.Count > 0 && node.Is(W, "instrText")) {
                open.Peek().Instruction?.Append(node.InnerText);
            }
        }
        foreach ((OfficeXmlNode begin, StringBuilder? instruction) in open) {
            if (instruction != null) targets[begin] = ReadTarget(instruction.ToString());
        }
    }

    /// <param name="instruction">The instruction of the field.</param>
    /// <param name="address">The address, when it has one.</param>
    /// <param name="switches">The switches of a link, with their arguments.</param>
    /// <param name="allowFormat">Whether to pass over switches that a link element cannot hold, such as <c>\* MERGEFORMAT</c>.</param>
    private static bool TryReadInstruction(string instruction, out string? address, out Dictionary<char, string> switches, bool allowFormat = false) {
        address = null;
        switches = new Dictionary<char, string>();
        int position = 0;
        if (Word(instruction, ref position) is not { } name || !string.Equals(name, FieldName, StringComparison.OrdinalIgnoreCase)) return false;
        while (true) {
            SkipSpaces(instruction, ref position);
            if (position >= instruction.Length) return true;
            if (instruction[position] != '\\') {
                if (address != null || Word(instruction, ref position) is not { Length: > 0 } target) return false;
                address = target;
                continue;
            }
            if (position + 1 >= instruction.Length) return false;
            char letter = char.ToLowerInvariant(instruction[position + 1]);
            position += 2;
            if (letter == 'h') {
                switches[letter] = string.Empty;
            } else if (letter is 'l' or 't' or 'o' or 's' && Word(instruction, ref position) is { } value) {
                switches[letter] = value;
            } else if (allowFormat && (letter is 'n' or 'm' || letter is '*' or '#' or '@' && Word(instruction, ref position) != null)) {
                continue;
            } else {
                return false;
            }
        }
    }

    private static void SkipSpaces(string text, ref int position) {
        while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
    }

    /// <summary>The next word or quoted argument; null at the end and for a quote that isn't closed.</summary>
    private static string? Word(string text, ref int position) {
        SkipSpaces(text, ref position);
        if (position >= text.Length) return null;
        bool quoted = text[position] == '"';
        if (quoted) position++;
        var word = new StringBuilder();
        for (; position < text.Length; position++) {
            char character = text[position];
            if (character == '\\' && position + 1 < text.Length && text[position + 1] is '\\' or '"') {
                word.Append(text[++position]);
            } else if (quoted ? character == '"' : char.IsWhiteSpace(character)) {
                position++;
                return word.ToString();
            } else {
                word.Append(character);
            }
        }
        return quoted ? null : word.ToString();
    }
}
