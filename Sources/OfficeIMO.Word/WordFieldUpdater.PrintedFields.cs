using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    /// <summary>A field that shows its stored result although Word calculates it for a printed page.</summary>
    internal readonly record struct KeptField(OfficeXmlNode Field, string Code, string Reason);

    /// <summary>
    /// Brings the <c>REF</c>, <c>SEQ</c>, <c>IF</c> and <c>SECTION</c> fields of the body up to date, as Word does for the page. A result
    /// that is not certain, or that is empty, leaves the stored text, and the field is returned. Locked fields and other kinds stay
    /// too. Page numbers depend on the layout; such a field without a result gets the number that the page breaks give.
    /// </summary>
    internal static IReadOnlyList<KeptField> UpdatePrintedFields(WordDocument document, CancellationToken cancellationToken) {
        List<MutableFieldCandidate> fields = EnumerateFields(document);
        return fields.Count == 0 ? Array.Empty<KeptField>() : new PrintedFieldUpdate(document, fields).Run(cancellationToken);
    }

    /// <summary>
    /// The number of a page as a field shows it, or null for a switch that is not known. Numbers in words and ordinals are English.
    /// </summary>
    internal static string? FormatPrintedPageNumber(WordFieldInventory.ParsedFieldInstruction parsed, int number, bool english) =>
        (english || !IsWrittenInWords(parsed.FormatSwitches)) &&
        TryFormatPageReferenceValue(number, parsed.FormatSwitches, parsed.NumericPictureSwitch, out string value, out _, out _) ? value : null;

    private static bool IsWrittenInWords(IReadOnlyList<WordFieldFormat> formats) =>
        GetLastMeaningfulFormat(formats) is WordFieldFormat.Ordinal or WordFieldFormat.CardText or WordFieldFormat.OrdText or WordFieldFormat.DollarText;

    /// <summary>
    /// Whether text with these run properties is in English, or in no stated language. What Word writes itself, such as "above" or
    /// "second", is only known there.
    /// </summary>
    internal static bool IsEnglishText(WordDocument document, OfficeXmlNode run) {
        string? language = Read(run.Child(FieldNamespace, "rPr"));
        if (language == null) {
            WordStyleCatalog styles = WordStyleCatalog.For(document);
            OfficeXmlNode paragraph = run.AncestorOrSelf(FieldNamespace, "p");
            language = ReadStyles(run.Child(FieldNamespace, "rPr").Child(FieldNamespace, "rStyle").Attribute(FieldNamespace, "val"), "character") ??
                ReadStyles(paragraph.Child(FieldNamespace, "pPr").Child(FieldNamespace, "pStyle").Attribute(FieldNamespace, "val") ?? styles.DefaultStyleId("paragraph"), "paragraph") ??
                Read(styles.DocumentDefaultsNode.Child(FieldNamespace, "rPrDefault").Child(FieldNamespace, "rPr"));

            string? ReadStyles(string? id, string type) => id == null ? null
                : styles.StyleChainNodes(id, type).Select(style => Read(style.Child(FieldNamespace, "rPr"))).FirstOrDefault(own => own != null);
        }
        return string.IsNullOrEmpty(language) || language!.StartsWith("en", StringComparison.OrdinalIgnoreCase);

        static string? Read(OfficeXmlNode properties) => properties.Child(FieldNamespace, "lang").Attribute(FieldNamespace, "val");
    }

    private sealed class PrintedFieldUpdate {
        private const int W = FieldNamespace;
        private readonly WordDocument _document;
        private readonly List<MutableFieldCandidate> _fields;
        private readonly FieldEvaluationState _state;
        private readonly Dictionary<int, WordFieldInventory.ParsedFieldInstruction> _parsed = new();
        // By the run or element a field begins with; one run can begin several.
        private readonly ILookup<OfficeXmlNode, MutableFieldCandidate> _byStart;
        private readonly HashSet<int> _holdsFields;
        private readonly HashSet<int> _settled = new();
        private readonly Dictionary<int, string> _kept = new();
        // The sequences whose next number is not known, up to a field that sets it.
        private readonly HashSet<string> _uncertainSequences = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<OfficeXmlNode, string?> _bookmarkTexts = new();
        private bool? _sectionsAreKnown;
        private readonly Lazy<ILookup<OfficeXmlNode, MutableFieldCandidate>> _byResultRun;

        internal PrintedFieldUpdate(WordDocument document, List<MutableFieldCandidate> fields) {
            _document = document;
            _fields = fields;
            _state = new FieldEvaluationState(document);
            _byStart = fields.ToLookup(field => field.AnchorElement);
            _holdsFields = new HashSet<int>(fields.Where(field => field.ContainingSequence != null && field.InstructionParentSequence == null)
                .Select(field => field.ContainingSequence!.Value));
            foreach (MutableFieldCandidate field in fields)
                if (field.AnchorElement.Ancestor(W, "fldSimple") is { Exists: true } simple) _holdsFields.UnionWith(_byStart[simple].Select(outer => outer.Sequence));
            _byResultRun = new Lazy<ILookup<OfficeXmlNode, MutableFieldCandidate>>(() =>
                fields.SelectMany(field => field.ResultRuns.Select(run => (Run: run, Field: field))).ToLookup(result => result.Run, result => result.Field));
        }

        internal IReadOnlyList<KeptField> Run(CancellationToken cancellationToken) {
            List<MutableFieldCandidate> body = SortFieldsForEvaluation(_fields).Where(field => field.LocationKind == WordFieldLocationKind.Body).ToList();
            // A reference can show a number that comes after it. Of the references, one shows another only after it.
            foreach (bool references in new[] { false, true }) {
                foreach (MutableFieldCandidate field in body) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (IsReference(field) != references) continue;
                    string? reason = Update(field);
                    if (reason == null) _settled.Add(field.Sequence);
                    else if (reason.Length > 0 && field.InstructionParentSequence == null && GetResultText(field).Length > 0) _kept[field.Sequence] = reason;
                }
            }
            return _kept.OrderBy(kept => kept.Key).Select(kept => new KeptField(_fields[kept.Key].AnchorElement, _fields[kept.Key].InstructionText, kept.Value)).ToArray();
        }

        private static bool IsIf(MutableFieldCandidate field) => WordConditionalField.GetKeyword(field.InstructionText) == "IF";

        private bool IsReference(MutableFieldCandidate field) => IsIf(field) || Parse(field).FieldType == WordFieldType.Ref;

        // The instruction can change while the fields in it are updated.
        private WordFieldInventory.ParsedFieldInstruction Parse(MutableFieldCandidate field) {
            if (_parsed.TryGetValue(field.Sequence, out WordFieldInventory.ParsedFieldInstruction? parsed)) return parsed;
            parsed = WordFieldInventory.ParseInstruction(field.InstructionText);
            if (!field.HasDynamicInstruction) _parsed.Add(field.Sequence, parsed);
            return parsed;
        }

        /// <summary>Updates a field. Returns null when its text is what Word shows, and otherwise why it is not, empty when that needs no report.</summary>
        private string? Update(MutableFieldCandidate field) {
            if (IsRemoved(field.AnchorElement)) return string.Empty;
            WordFieldInventory.ParsedFieldInstruction parsed = Parse(field);
            if (IsIf(field)) return UpdateIf(field);
            switch (parsed.FieldType) {
                case WordFieldType.Seq: return UpdateSequence(field, parsed);
                case WordFieldType.Ref:
                case WordFieldType.Section:
                    if (field.IsLocked || IsInLockedField(field)) return null;
                    if (FindObstacle(field) is { } obstacle) return obstacle;
                    if (parsed.FieldType == WordFieldType.Section) return KnowsSections() ? Write(field, parsed) : "the sections around it are not clear";
                    // Where the bookmark stands is read with the page references.
                    if (parsed.Switches.Any(part => part.Equals("\\p", StringComparison.OrdinalIgnoreCase))) return string.Empty;
                    if (HasReferenceListSwitch(parsed.Switches)) return "the paragraph number of its bookmark is not counted again";
                    return KnowsReference(parsed) ? Write(field, parsed) : "the text of its bookmark is missing, empty or more than plain text";
                case WordFieldType.Page or WordFieldType.NumPages or WordFieldType.PageRef:
                    if (GetResultText(field).Length == 0 && !field.IsLocked && !IsInLockedField(field) && FindObstacle(field) == null) Write(field, parsed);
                    return string.Empty;
                // Word leaves these as they are stored.
                case WordFieldType.Formula or WordFieldType.Quote or WordFieldType.Author or WordFieldType.Title or WordFieldType.DocProperty or
                    WordFieldType.FileName or WordFieldType.NumWords or WordFieldType.MergeField or WordFieldType.Hyperlink:
                    return null;
                default: return string.Empty;
            }
        }

        private string? UpdateIf(MutableFieldCandidate field) {
            if (field.IsLocked || IsInLockedField(field)) return null;
            if (FindObstacle(field) is { } obstacle) return obstacle;
            for (int inner = field.Sequence + 1; inner < _fields.Count && ContainingFields(_fields[inner], _fields).Contains(field); inner++)
                if (!_settled.Contains(inner)) return "the result of a field in it is not certain";
            string instruction = field.ConditionalInstructionText;
            if (!WordConditionalField.TryEvaluateIf(instruction, out string value, out string message)) return message;
            return WordConditionalField.IsSettled(instruction) ? WriteText(field, value) : "its comparison depends on the regional settings";
        }

        private string? UpdateSequence(MutableFieldCandidate field, WordFieldInventory.ParsedFieldInstruction parsed) {
            string? name = parsed.Instructions.FirstOrDefault();
            if (string.IsNullOrWhiteSpace(name)) return "it names no sequence";
            name = TrimQuotes(name!);
            // Word shows an error for a switch it does not know, and counts on without that field.
            if (parsed.Switches.Any(part => part.Length > 1 && "chnrs".IndexOf(char.ToLowerInvariant(part[1])) < 0)) return "it has a switch that is not known";
            if (field.HasDynamicInstruction || parsed.Instructions.Count > 1 || parsed.Diagnostics.Count > 0) return Lose();
            if (!TryCountSequence(field, parsed, _state, out int number, out SequenceSwitches switches, out _, out _))
                return parsed.Switches.Contains("\\c") ? "the sequence has no number before it" : Lose();
            if (switches.ResetValue.HasValue) _uncertainSequences.Remove(name);
            if (_uncertainSequences.Contains(name)) return "a number before it in the sequence is not certain";
            // A locked field counts too.
            if (field.IsLocked || IsInLockedField(field)) return null;
            if (FindObstacle(field) is { } obstacle) return obstacle;
            if (IsWrittenInWords(parsed.FormatSwitches) && !IsEnglishText(_document, GetFormattingRun(field))) return "its number is in words of another language";
            return TryFormatSequence(number, switches, parsed, out string? value, out _, out string message) ? WriteText(field, value!) : message;

            string Lose() {
                _uncertainSequences.Add(name);
                return "its number in the sequence is not certain";
            }
        }

        private string? Write(MutableFieldCandidate field, WordFieldInventory.ParsedFieldInstruction parsed) {
            if (parsed.Diagnostics.Count > 0) return string.Join(" ", parsed.Diagnostics);
            if (IsWrittenInWords(parsed.FormatSwitches) && !IsEnglishText(_document, GetFormattingRun(field))) return "its number is in words of another language";
            return TryEvaluate(_document, field, parsed, _state, default, out string? value, out _, out string message, out _) ? WriteText(field, value!) : message;
        }

        private string? WriteText(MutableFieldCandidate field, string value) {
            string stored = GetResultText(field);
            if (value == stored) return null;
            // Word shows nothing there, which would hide what the document stores.
            if (value.Length == 0) return "its result is empty";
            bool creates = !GetResultTexts(field).Any();
            WriteResultText(_document, field, value);
            List<OfficeXmlNode> runs = GetResultTexts(field).Select(text => text.Parent).Distinct().ToList();
            if (creates && field.AnchorElement.Child(W, "rPr") is { Exists: true } properties)
                foreach (OfficeXmlNode run in runs) run.InsertBefore(properties.Clone(), run.FirstChild);
            foreach (OfficeXmlNode run in runs) WordParagraph.MarkRightToLeftRun(run);
            return null;
        }

        private static OfficeXmlNode GetFormattingRun(MutableFieldCandidate field) =>
            GetResultTexts(field).Select(text => text.Parent).DefaultIfEmpty(field.AnchorElement).First();

        private static bool IsRemoved(OfficeXmlNode node) => node.Ancestor(W, "del").Exists || node.Ancestor(W, "moveFrom").Exists;

        private bool IsInLockedField(MutableFieldCandidate field) => EnumerateOuter(field).Any(outer => outer.IsLocked);

        /// <summary>The fields around this one, complex and simple.</summary>
        private IEnumerable<MutableFieldCandidate> EnumerateOuter(MutableFieldCandidate field) {
            foreach (MutableFieldCandidate outer in ContainingFields(field, _fields)) yield return outer;
            for (OfficeXmlNode simple = field.AnchorElement.Ancestor(W, "fldSimple"); simple.Exists; simple = simple.Ancestor(W, "fldSimple"))
                foreach (MutableFieldCandidate outer in _byStart[simple]) yield return outer;
        }

        /// <summary>Why the result of a field cannot be replaced, or null.</summary>
        private string? FindObstacle(MutableFieldCandidate field) {
            if (!field.SimpleField.Exists && field.EndRun.IsNone) return "it has no end";
            if (_holdsFields.Contains(field.Sequence)) return "its stored result holds other fields";
            // Word replaces the result of such a field, and with it the fields in it.
            if (field.InstructionParentSequence == null && EnumerateOuter(field).Any(outer => IsIf(outer) ||
                    Parse(outer).FieldType is not (WordFieldType.Hyperlink or WordFieldType.MergeField or WordFieldType.Quote)))
                return "it stands in the result of another field";
            if (field.SimpleField.Exists) return IsPlain(WordFieldInventory.EnumerateFieldContent(field.SimpleField), out _) ? null : "its stored result is more than plain text";
            return IsPlain(EnumerateComplex(field), out _) ? null : "it is more than plain text";
        }

        private static IEnumerable<OfficeXmlNode> EnumerateComplex(MutableFieldCandidate field) {
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContentAfter(field.Marker)) {
                if (node.Parent == field.EndRun && node.Is(W, "fldChar") && node.Attribute(W, "fldCharType") == "end") yield break;
                yield return node;
            }
        }

        private bool KnowsReference(WordFieldInventory.ParsedFieldInstruction parsed) {
            if (GetBookmarkInstruction(parsed) is not { } name || _state.Positions.FindBookmark(name) is not { Exists: true } bookmark) return false;
            if (!_bookmarkTexts.TryGetValue(bookmark, out string? text)) _bookmarkTexts.Add(bookmark, text = ReadBookmark(bookmark));
            return !string.IsNullOrEmpty(text);
        }

        /// <summary>The text of a bookmark that holds nothing else, or null. Fields count with their result when that is settled.</summary>
        private string? ReadBookmark(OfficeXmlNode bookmark) {
            string? id = bookmark.Attribute(W, "id");
            for (OfficeXmlNode simple = bookmark.Ancestor(W, "fldSimple"); simple.Exists; simple = simple.Ancestor(W, "fldSimple"))
                if (_byStart[simple].Any(field => !_settled.Contains(field.Sequence))) return null;
            bool ended = false;
            bool plain = IsPlain(Enumerate(), out string text, readsFields: true);
            return plain && ended ? text : null;

            IEnumerable<OfficeXmlNode> Enumerate() {
                foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContentAfter(bookmark)) {
                    if (node.Is(W, "bookmarkEnd") && node.Attribute(W, "id") == id) {
                        ended = true;
                        yield break;
                    }
                    yield return node;
                }
            }
        }

        private bool IsPlain(IEnumerable<OfficeXmlNode> nodes, out string text, bool readsFields = false) {
            var content = new System.Text.StringBuilder();
            text = string.Empty;
            OfficeXmlNode properties = default;
            foreach (OfficeXmlNode node in nodes) {
                if (properties.Exists && node.IsInside(properties)) {
                    if (readsFields && node.Is(W, "vanish") && node.Attribute(W, "val") is not ("0" or "false" or "off")) return false;
                    continue;
                }
                if (node.Is(W, "rPr")) {
                    properties = node;
                    continue;
                }
                if (node.Is(W, "t")) {
                    // A bookmark can begin within the result of a field.
                    if (readsFields && _byResultRun.Value[node.Parent].Any(field => !_settled.Contains(field.Sequence))) return false;
                    content.Append(node.InnerText);
                    continue;
                }
                if (readsFields && (node.Is(W, "fldSimple") || node.Is(W, "fldChar") && node.Attribute(W, "fldCharType") == "begin") &&
                    _byStart[node.Is(W, "fldChar") ? node.Parent : node].Any(field => !_settled.Contains(field.Sequence) || field.InstructionParentSequence != null)) return false;
                if (node.NamespaceId != W || node.LocalName is not ("r" or "fldChar" or "instrText" or "fldSimple" or "hyperlink" or "smartTag" or "smartTagPr" or "ins" or "proofErr" or
                    "bookmarkStart" or "bookmarkEnd" or "lastRenderedPageBreak")) return false;
            }
            text = content.ToString();
            return true;
        }

        /// <summary>Whether every section ends with a paragraph of the body itself, which is where they are counted.</summary>
        private bool KnowsSections() => _sectionsAreKnown ??= WordFieldInventory.EnumerateFieldContent(WordFieldInventory.BodyNode(_document))
            .Where(node => node.Is(W, "sectPr")).All(section => section.Parent.Is(W, "body") || section.Parent.Parent.Parent.Is(W, "body"));
    }
}
