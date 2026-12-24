using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;

namespace OfficeIMO.Word {

    /// <summary>
    /// Enumerates field codes available in Word documents. For
    /// related format switches see the
    /// <see href="https://support.microsoft.com/en-us/office/list-of-field-codes-in-word-1ad6d91a-55a7-4a8d-b535-cf7888659a51">Microsoft documentation</see>.
    /// </summary>
    public enum WordFieldType {
        /// <summary>AddressBlock field code.</summary>
        AddressBlock,
        /// <summary>Advance field code.</summary>
        Advance,
        /// <summary>Ask field code.</summary>
        Ask,
        /// <summary>Author field code.</summary>
        Author,
        /// <summary>AutoNum field code.</summary>
        AutoNum,
        /// <summary>AutoNumLgl field code.</summary>
        AutoNumLgl,
        /// <summary>AutoNumOut field code.</summary>
        AutoNumOut,
        /// <summary>AutoText field code.</summary>
        AutoText,
        /// <summary>AutoTextList field code.</summary>
        AutoTextList,
        /// <summary>Bibliography field code.</summary>
        Bibliography,
        /// <summary>Citation field code.</summary>
        Citation,
        /// <summary>Comments field code.</summary>
        Comments,
        /// <summary>Compare field code.</summary>
        Compare,
        /// <summary>CreateDate field code.</summary>
        CreateDate,
        /// <summary>Database field code.</summary>
        Database,
        /// <summary>Date field code.</summary>
        Date,
        /// <summary>DocProperty field code.</summary>
        DocProperty,
        /// <summary>DocVariable field code.</summary>
        DocVariable,
        /// <summary>Embed field code.</summary>
        Embed,
        /// <summary>FileName field code.</summary>
        FileName,
        /// <summary>FileSize field code.</summary>
        FileSize,
        /// <summary>GoToButton field code.</summary>
        GoToButton,
        /// <summary>GreetingLine field code.</summary>
        GreetingLine,
        /// <summary>Hyperlink field code.</summary>
        Hyperlink,
        /// <summary>IncludePicture field code.</summary>
        IncludePicture,
        /// <summary>IncludeText field code.</summary>
        IncludeText,
        /// <summary>Index field code.</summary>
        Index,
        /// <summary>Info field code.</summary>
        Info,
        /// <summary>Keywords field code.</summary>
        Keywords,
        /// <summary>LastSavedBy field code.</summary>
        LastSavedBy,
        /// <summary>Link field code.</summary>
        Link,
        /// <summary>ListNum field code.</summary>
        ListNum,
        /// <summary>MacroButton field code.</summary>
        MacroButton,
        /// <summary>MergeField field code.</summary>
        MergeField,
        /// <summary>MergeRec field code.</summary>
        MergeRec,
        /// <summary>MergeSeq field code.</summary>
        MergeSeq,
        /// <summary>Next field code.</summary>
        Next,
        /// <summary>NextIf field code.</summary>
        NextIf,
        /// <summary>NoteRef field code.</summary>
        NoteRef,
        /// <summary>NumChars field code.</summary>
        NumChars,
        /// <summary>NumPages field code.</summary>
        NumPages,
        /// <summary>NumWords field code.</summary>
        NumWords,
        /// <summary>Page field code.</summary>
        Page,
        /// <summary>PageRef field code.</summary>
        PageRef,
        /// <summary>Print field code.</summary>
        Print,
        /// <summary>PrintDate field code.</summary>
        PrintDate,
        /// <summary>Private field code.</summary>
        Private,
        /// <summary>Quote field code.</summary>
        Quote,
        /// <summary>RD field code.</summary>
        RD,
        /// <summary>Ref field code.</summary>
        Ref,
        /// <summary>RevNum field code.</summary>
        RevNum,
        /// <summary>SaveDate field code.</summary>
        SaveDate,
        /// <summary>Section field code.</summary>
        Section,
        /// <summary>SectionPages field code.</summary>
        SectionPages,
        /// <summary>Seq field code.</summary>
        Seq,
        /// <summary>Set field code.</summary>
        Set,
        /// <summary>SkipIf field code.</summary>
        SkipIf,
        /// <summary>StyleRef field code.</summary>
        StyleRef,
        /// <summary>Subject field code.</summary>
        Subject,
        /// <summary>Symbol field code.</summary>
        Symbol,
        /// <summary>TA field code.</summary>
        TA,
        /// <summary>TC field code.</summary>
        TC,
        /// <summary>Template field code.</summary>
        Template,
        /// <summary>Time field code.</summary>
        Time,
        /// <summary>Title field code.</summary>
        Title,
        /// <summary>TOA field code.</summary>
        TOA,
        /// <summary>TOC field code.</summary>
        TOC,
        /// <summary>UserAddress field code.</summary>
        UserAddress,
        /// <summary>UserInitials field code.</summary>
        UserInitials,
        /// <summary>UserName field code.</summary>
        UserName,
        /// <summary>Index entry field code.</summary>
        XE,
        /// <summary>Formula field code, represented in Word field instructions as an equals expression.</summary>
        Formula,
        /// <summary>EQ mathematical equation field code used by legacy Word and RTF.</summary>
        EQ,
        /// <summary>If field code, which shows one of two results depending on a comparison.</summary>
        If
    }

    /// <summary>
    /// Specifies format switches for Word field codes.
    /// </summary>
    public enum WordFieldFormat {
        /// <summary>Lower format switch.</summary>
        Lower,
        /// <summary>Upper format switch.</summary>
        Upper,
        /// <summary>FirstCap format switch.</summary>
        FirstCap,
        /// <summary>Caps format switch.</summary>
        Caps,
        /// <summary>Mergeformat format switch.</summary>
        MergeFormat,
        /// <summary>Roman format switch.</summary>
        UpperRoman,
        /// <summary>roman format switch.</summary>
        LowerRoman,
        /// <summary>Arabic format switch.</summary>
        Arabic,
        /// <summary>Alphabetical format switch.</summary>
        LowerLetter,
        /// <summary>ALPHABETICAL format switch.</summary>
        UpperLetter,
        /// <summary>Ordinal format switch.</summary>
        Ordinal,
        /// <summary>OrdText format switch.</summary>
        OrdText,
        /// <summary>CardText format switch.</summary>
        CardText,
        /// <summary>DollarText format switch.</summary>
        DollarText,
        /// <summary>Hex format switch.</summary>
        Hex,
        /// <summary>CharFormat format switch.</summary>
        CharFormat,
    }

    /// <summary>
    /// Represents a field element within a Word document.
    /// </summary>
    public sealed partial class WordField : WordElement {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private WordParagraph? _authoringParagraph;

        /// <summary>Gets the containing paragraph handle for continuing paragraph authoring.</summary>
        public WordParagraph Paragraph {
            get {
                if (_authoringParagraph != null) return _authoringParagraph;
                ResolveNodes();
                return WordParagraph.WrapField(_document, _paragraph, _simpleField, _runs);
            }
        }

        private WordDocument _document;
        private OfficeXmlNode _paragraph;
        private OfficeXmlNode _simpleField;
        private readonly List<OfficeXmlNode> _runs;

        /// <summary>
        /// The w:fldSimple element of a simple field in the tree the field is currently in, or none for a field stored as runs.
        /// </summary>
        internal OfficeXmlNode SimpleFieldNode {
            get {
                ResolveNodes(throwWhenDetached: false);
                return _simpleField;
            }
        }

        /// <summary>
        /// Gets the type of the current field.
        /// </summary>
        public WordFieldType? FieldType => GetParsedField().WordFieldType;

        /// <summary>
        /// Gets the format switches applied to the field.
        /// </summary>
        public IReadOnlyList<WordFieldFormat> FieldFormat => new List<WordFieldFormat>(GetParsedField().FormatSwitches);

        /// <summary>
        /// Gets the raw switch parameters from the field code.
        /// </summary>
        public IReadOnlyList<String> FieldSwitches => new List<String>(GetParsedField().Switches);

        /// <summary>
        /// Gets the instructions portion of the field code.
        /// </summary>
        public IReadOnlyList<String> FieldInstructions => new List<String>(GetParsedField().Instructions);

        private string? _parsedFieldCode;
        private WordFieldParser? _parsedField;

        // Reading several properties of one field would otherwise parse the same code each time.
        // The cache is keyed by the current field code, so edits to the instruction are picked up.
        private WordFieldParser GetParsedField() {
            string fieldCode = Field;
            WordFieldParser? parsed = _parsedField;
            if (parsed == null || !string.Equals(_parsedFieldCode, fieldCode, StringComparison.Ordinal)) {
                parsed = new WordFieldParser(fieldCode);
                _parsedField = parsed;
                _parsedFieldCode = fieldCode;
            }
            return parsed;
        }

        /// <summary>
        /// Gets the raw field code.
        /// </summary>
        public string Field {
            get {
                ResolveNodes();
                if (_simpleField.Exists) return _simpleField.Attribute(W, "instr") ?? string.Empty;
                var instruction = new StringBuilder();
                foreach (OfficeXmlNode run in _runs) instruction.Append(run.Child(W, "instrText").InnerText);
                return instruction.ToString();
            }
        }

        /// <summary>Gets or sets a value indicating whether the field is marked dirty.</summary>
        public bool UpdateField {
            get => GetFlag("dirty");
            set => SetFlag("dirty", value);
        }

        /// <summary>Gets or sets a value indicating whether the field is locked.</summary>
        public bool LockField {
            get => GetFlag("fldLock");
            set => SetFlag("fldLock", value);
        }

        private bool GetFlag(string attribute) {
            ResolveNodes();
            if (_simpleField.Exists) return WordFieldInventory.ReadFlag(_simpleField, attribute);
            foreach (OfficeXmlNode run in _runs) {
                OfficeXmlNode marker = run.Child(W, "fldChar");
                if (marker.Exists) return WordFieldInventory.ReadFlag(marker, attribute);
            }
            return false;
        }

        /// <summary>The element that carries the field's <c>w:dirty</c> attribute: the simple field, or the first field character.</summary>
        internal OfficeXmlNode UpdateMarker => _simpleField.Exists ? _simpleField : _runs[0].Child(W, "fldChar");

        private void SetFlag(string attribute, bool value) => SetFlag(attribute, value ? "true" : "false");

        private void SetFlag(string attribute, string token) {
            ResolveNodes()?.MarkChanged();
            if (_simpleField.Exists) {
                _simpleField.SetAttribute(W, attribute, token);
                return;
            }
            foreach (OfficeXmlNode run in _runs) {
                OfficeXmlNode marker = run.Child(W, "fldChar");
                if (marker.Exists) marker.SetAttribute(W, attribute, token);
            }
        }

        /// <summary>Gets or sets the display text of the field.</summary>
        public string Text {
            get {
                ResolveNodes();
                var text = new StringBuilder();
                foreach (OfficeXmlNode item in ResultChildren())
                    text.Append(WordOwnedText.ReadVisibleFieldRunChild(item));
                return text.ToString();
            }
            set {
                WordPackageModel? model = ResolveNodes();
                bool first = true;
                foreach (OfficeXmlNode child in ResultChildren().ToList()) {
                    if (child.Is(W, "t")) {
                        if (first) SetResultText(child);
                        else child.SetInnerText(string.Empty);
                    } else if (WordOwnedText.ReadVisibleRunControl(child) != null) {
                        OfficeXmlNode parent = child.Parent;
                        if (first) SetResultText(parent.InsertBefore(parent.CreateElement(W, "t"), child));
                        child.Remove();
                    }
                }

                void SetResultText(OfficeXmlNode text) {
                    text.SetInnerText(value ?? string.Empty);
                    text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                    model?.MarkChanged();
                    first = false;
                }
            }
        }

        internal void SetResultText(string value) {
            WordPackageModel? model = ResolveNodes();
            value ??= string.Empty;
            List<OfficeXmlNode> result = ResultChildren()
                .Where(child => child.Is(W, "t") || WordOwnedText.ReadVisibleRunControl(child) != null).ToList();
            if (result.Count > 0) {
                WordOwnedText.Write(result[0].Parent, value, sourceChildren: result);
            } else if (_simpleField.Exists) {
                OfficeXmlNode run = WordParagraph.InsertBeforeTerminalExtension(_simpleField, _simpleField.CreateElement(W, "r"));
                _runs.Add(run);
                WordOwnedText.Write(run, value);
            } else {
                OfficeXmlNode end = WordComplexFieldRunVisibility.FindOuterEnd(_runs, out bool hasSeparator);
                if (end.IsNone) return;
                OfficeXmlNode run = end.Parent;
                if (!hasSeparator) {
                    OfficeXmlNode separator = run.CreateElement(W, "fldChar");
                    separator.SetAttribute(W, "fldCharType", "separate");
                    run.InsertBefore(separator, end);
                }
                // Seed the result at the exact boundary, even when markers share the closing run.
                OfficeXmlNode text = run.InsertBefore(run.CreateElement(W, "t"), end);
                WordOwnedText.Write(run, value, sourceChildren: new[] { text });
            }
            model?.MarkChanged();
        }

        private IEnumerable<OfficeXmlNode> ResultChildren() =>
            WordComplexFieldRunVisibility.EnumerateResultChildren(_runs, simpleField: _simpleField.Exists);

        internal WordField(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode simpleField,
            List<OfficeXmlNode>? runs = null) {
            _document = document;
            _paragraph = paragraph;
            _simpleField = simpleField;
            _runs = runs ?? simpleField.Children(W, "r").ToList();
        }

        // Field wrappers may outlive the owned package, just like their containing paragraphs.
        private WordPackageModel? ResolveNodes(bool throwWhenDetached = true) {
            if (_document._movedNodes != null) FollowMovedNodes();
            if (_paragraph.Tree is not { } tree) return null;
            if (_document._ownedModel is { } model && _document.OwnsWordTree(model, tree)) return model;

            WordPackageModel? copy = _document.DisposedReadModel;
            OfficeXmlTree? copyTree = copy == null ? null : _document.GetDisposedWordTree(copy, tree);
            if (copyTree == null) {
                if (!throwWhenDetached) return null;
                throw new InvalidOperationException("The field is no longer part of the document.");
            }
            if (!ReferenceEquals(copyTree, tree)) {
                _paragraph = CopyOf(_paragraph);
                _simpleField = CopyOf(_simpleField);
                for (int index = 0; index < _runs.Count; index++) _runs[index] = CopyOf(_runs[index]);
            }
            return copy;

            OfficeXmlNode CopyOf(OfficeXmlNode node) => node.IsNone
                ? default : new OfficeXmlNode(copyTree!, _document.DisposedCopyNode(tree, node.Node));
        }

        // A field authored in a paragraph that was later attached in another tree follows the copy of its elements.
        private void FollowMovedNodes() {
            while (_paragraph.Tree is { } tree && _document._movedNodes is { } moves &&
                moves.TryFollow(tree, _paragraph.Node, out WordMovedNodes.Destination destination)) {
                _paragraph = new OfficeXmlNode(destination.Tree, destination.Node);
                _simpleField = moves.Map(tree, _simpleField);
                for (int index = 0; index < _runs.Count; index++) _runs[index] = moves.Map(tree, _runs[index]);
                _document = destination.Document;
            }
        }

        internal void SetAuthoringParagraph(WordParagraph paragraph) => _authoringParagraph = paragraph;

        /// <summary>
        /// Writes a simple field as field characters, instruction and result runs in its place, and returns the field's
        /// runs. A field already stored as runs is returned as it is. The result keeps its structure (hyperlinks,
        /// bookmarks and other containers), simple fields nested in it are written as runs too, and result content that
        /// isn't a run, such as an equation, is added to <paramref name="otherContent"/>.
        /// </summary>
        internal List<OfficeXmlNode> ExpandSimpleFieldToRuns(List<OfficeXmlNode>? otherContent = null) {
            WordPackageModel? model = ResolveNodes();
            OfficeXmlNode simple = _simpleField;
            if (!simple.Exists) return _runs;
            List<OfficeXmlNode> runs = ExpandSimpleField(_document, simple, otherContent);
            _simpleField = default;
            _runs.Clear();
            _runs.AddRange(runs);
            model?.MarkChanged();
            return _runs;
        }

        private static List<OfficeXmlNode> ExpandSimpleField(WordDocument document, OfficeXmlNode simple, List<OfficeXmlNode>? otherContent) {
            List<OfficeXmlNode> results = simple.Children().ToList();
            OfficeXmlNode properties = WordRevisionRecorder.LiveRuns(simple).Select(run => run.Child(W, "rPr")).FirstOrDefault(child => child.Exists);
            var runs = new List<OfficeXmlNode>();
            OfficeXmlNode begin = FieldCharacterRun("begin");
            OfficeXmlNode beginMarker = begin.Child(W, "fldChar");
            foreach (string flag in new[] { "fldLock", "dirty" }) {
                if (simple.Attribute(W, flag) is { } value) beginMarker.SetAttribute(W, flag, value);
            }
            document.MovePropertyField(simple, beginMarker);
            runs.Add(begin);
            OfficeXmlNode instruction = NewRun();
            OfficeXmlNode instructionText = instruction.Append(instruction.CreateElement(W, "instrText"));
            instructionText.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            instructionText.SetInnerText(simple.Attribute(W, "instr") ?? string.Empty);
            runs.Add(instruction);
            // Field data belongs to the field marker, not the paragraph.
            foreach (OfficeXmlNode data in results.Where(child => child.Is(W, "fldData")).ToList()) {
                results.Remove(data);
                data.Remove();
                beginMarker.Append(data);
            }
            OfficeXmlNode separate = results.Count > 0 ? FieldCharacterRun("separate") : default;
            if (separate.Exists) runs.Add(separate);
            OfficeXmlNode end = FieldCharacterRun("end");
            OfficeXmlNode parent = simple.Parent;
            foreach (OfficeXmlNode run in runs) parent.InsertBefore(run, simple);
            foreach (OfficeXmlNode result in results) {
                result.Remove();
                parent.InsertBefore(result, simple);
            }
            parent.InsertBefore(end, simple);
            simple.Remove();

            foreach (OfficeXmlNode result in results) {
                if (result.Is(W, "fldSimple")) {
                    runs.AddRange(ExpandSimpleField(document, result, otherContent));
                } else if (result.Is(W, "r")) {
                    runs.Add(result);
                } else if (result.NamespaceId == W) {
                    foreach (OfficeXmlNode nested in result.Descendants(W, "fldSimple").ToList()) {
                        if (nested.Parent.Exists) ExpandSimpleField(document, nested, otherContent);
                    }
                    runs.AddRange(WordRevisionRecorder.LiveRuns(result));
                    if (otherContent != null) CollectOtherContent(result, otherContent);
                } else {
                    otherContent?.Add(result);
                }
            }
            runs.Add(end);
            return runs;

            OfficeXmlNode NewRun() {
                OfficeXmlNode run = simple.CreateElement(W, "r");
                if (properties.Exists) run.Append(properties.Clone());
                return run;
            }

            OfficeXmlNode FieldCharacterRun(string type) {
                OfficeXmlNode run = NewRun();
                run.Append(run.CreateElement(W, "fldChar")).SetAttribute(W, "fldCharType", type);
                return run;
            }
        }

        /// <summary>
        /// Adds the content of a WordprocessingML wrapper that isn't a run, such as an equation in a hyperlink, leaving
        /// the wrapper in place. Content already deleted is skipped.
        /// </summary>
        private static void CollectOtherContent(OfficeXmlNode wrapper, List<OfficeXmlNode> otherContent) {
            foreach (OfficeXmlNode child in wrapper.Children().ToList()) {
                if (child.NamespaceId != W) {
                    otherContent.Add(child);
                } else if (!child.Is(W, "r") && child.LocalName is not ("del" or "moveFrom")) {
                    CollectOtherContent(child, otherContent);
                }
            }
        }

        internal (OfficeXmlNode SimpleField, List<OfficeXmlNode> Runs) CurrentNodes() {
            ResolveNodes();
            return (_simpleField, _runs);
        }
    }
}
