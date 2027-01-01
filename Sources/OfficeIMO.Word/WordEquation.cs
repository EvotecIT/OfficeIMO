using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Identifies the native representation that backs a Word equation.</summary>
    public enum WordEquationRepresentation {
        /// <summary>Office Math Markup Language used by DOCX.</summary>
        Omml,
        /// <summary>Word EQ field used by legacy DOC and RTF.</summary>
        EquationField
    }

    /// <summary>
    /// Encapsulates an OMML equation or a legacy Word <c>EQ</c> field.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed class WordEquation : WordElement {
        /// <summary>Gets the paragraph handle containing this equation.</summary>
        public WordParagraph Paragraph { get; private set; }

        private OfficeXmlNode _math;
        private readonly OfficeXmlNode _mathContainer;
        private WordField? _field;
        private const int M = OfficeXmlNamespaces.Math;
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private const int MaximumInlineDepth = 128;

        internal WordEquation(WordParagraph paragraph, OfficeXmlNode equation, OfficeXmlNode mathContainer = default) {
            Paragraph = paragraph;
            _math = paragraph._document.TrackRetainedNode(equation);
            _mathContainer = mathContainer;
        }

        internal WordEquation(WordParagraph paragraph, WordField field) {
            Paragraph = paragraph;
            _field = field;
        }

        /// <summary>Gets the native equation representation.</summary>
        public WordEquationRepresentation Representation => MathNode.IsNone
            ? WordEquationRepresentation.EquationField
            : WordEquationRepresentation.Omml;

        /// <summary>
        /// Gets or sets deterministic visible equation text. Setting OMML text replaces the structured
        /// expression with one math text run; setting an EQ field updates its cached display result.
        /// </summary>
        public string Text {
            get {
                OfficeXmlNode math = MathNode;
                if (!math.IsNone) return OfficeMathText.GetText(math);
                return _field?.Text ?? string.Empty;
            }
            set {
                OfficeXmlNode math = MathNode;
                if (!math.IsNone) {
                    Paragraph.MarkInlineEdit(math);
                    WordMath.SetText(math, value);
                    return;
                }
                _field?.SetResultText(value);
            }
        }

        internal string GetText(int maxDepth) => !MathNode.IsNone
            ? OfficeMathText.GetText(MathNode, maxDepth)
            : _field?.Text ?? string.Empty;

        internal string GetText(long maxCharacters, int maxDepth) => !MathNode.IsNone
            ? OfficeMathText.GetText(MathNode, maxCharacters, maxDepth)
            : _field?.Text ?? string.Empty;

        /// <summary>Gets raw OMML when the equation is backed by DOCX math markup; otherwise <c>null</c>.</summary>
        public string? Omml {
            get {
                OfficeXmlNode math = MathNode;
                if (math.IsNone) return null;
                string markup = Encoding.UTF8.GetString(math.OuterXml());
                if (math.Tree == null) return markup;
                return System.Xml.Linq.XElement.Parse(markup, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                    .ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            }
        }

        /// <summary>Gets the raw EQ field instruction when the equation is field-backed; otherwise <c>null</c>.</summary>
        public string? FieldInstruction => _field?.Field;

        /// <summary>Projects the equation to LaTeX. Field-backed equations fall back to their cached display text.</summary>
        public string ToLatex() => !MathNode.IsNone ? OfficeMathMarkup.ToLatex(ToExpression()) : Text;

        /// <summary>Projects the equation to MathML. Field-backed equations use a safe <c>mtext</c> fallback.</summary>
        public string ToMathMl() => ToMathMl(long.MaxValue);

        internal string ToMathMl(long maxCharacters, int maxDepth = OfficeMathText.DefaultMaximumProjectionDepth) =>
            WordMath.ToMathMl(!MathNode.IsNone ? WordMath.ToExpression(MathNode, maxDepth) : ToExpression(), maxCharacters);

        /// <summary>Projects this equation into the reusable OfficeIMO math expression tree.</summary>
        public OfficeMathExpression ToExpression() => !MathNode.IsNone
            ? WordMath.ToExpression(MathNode)
            : OfficeIMO.Drawing.OfficeMath.Text(Text);

        /// <summary>Renders this equation through the shared dependency-free math renderer.</summary>
        public OfficeDrawing ToDrawing(OfficeMathRenderOptions? options = null) => OfficeMathRenderer.Render(ToExpression(), options);

        /// <summary>
        /// Whether the equation stands on its own line as a display equation, rather than inside the text or a link, or after a list number.
        /// </summary>
        internal bool IsDisplay => (MathNode.Is(M, "oMathPara") ? !SharesLine(MathNode) : StandsAlone(MathNode)) && !Paragraph.IsListItem &&
            MathNode.Ancestor(WordXml.W, "hyperlink").IsNone;

        /// <summary>Word sets a display equation inside the line when its paragraph holds text beside it, deleted text included.</summary>
        internal static bool SharesLine(OfficeXmlNode math) {
            OfficeXmlNode paragraph = math.Ancestors().FirstOrDefault(node => node.IsW("p"));
            if (paragraph.IsNone) return false;
            OfficeXmlNode[] content = paragraph.WElements("r").Concat(paragraph.Elements()
                    .Where(node => node.IsW("ins") || node.IsW("del") || node.IsW("hyperlink")).SelectMany(node => node.WElements("r")))
                .SelectMany(run => run.Elements()).ToArray();
            // A line break can put the equation on a line of its own.
            return !content.Any(node => node.IsW("br") || node.IsW("cr")) &&
                content.Any(node => (node.IsW("t") || node.IsW("delText")) && !string.IsNullOrWhiteSpace(node.InnerText));
        }

        /// <summary>Word sets an equation inside the text on its own line when the paragraph holds nothing else.</summary>
        internal static bool StandsAlone(OfficeXmlNode math) => math.Is(M, "oMath") && math.Parent.IsW("p") &&
            !math.Parent.DescendantElements().Any(node => node != math && !node.Ancestors().Contains(math) &&
                (node.Is(M, "oMath") || node.IsW("r") && node.Elements().Any(content => !content.IsW("rPr"))));

        /// <summary>Whether the equation is one array spread over the width of the column, which leaves no room beside it.</summary>
        internal bool FillsColumn => WordMath.FillsColumn(MathNode);

        /// <summary>How far Word indents the continuation lines of a wrapped display equation, in points.</summary>
        internal double WrapIndent => WordMath.ReadWrapIndent(WordConverterNodes.SettingsNode(Paragraph._document));

        /// <summary>
        /// The equation as Word sets it on the page, split where a long equation may wrap; empty for an EQ field.
        /// </summary>
        internal IReadOnlyList<WordEquationLayoutPiece> ToLayoutPieces(Func<OfficeXmlNode, OfficeColor?>? color = null) => MathNode.IsNone
            ? Array.Empty<WordEquationLayoutPiece>()
            : WordMath.ToLayoutPieces(MathNode, WordConverterNodes.SettingsNode(Paragraph._document), IsDisplay, color);

        /// <summary>Replaces this equation with an editable OMML representation of a shared expression.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal WordEquation SetExpression(OfficeMathExpression expression) {
            ArgumentNullException.ThrowIfNull(expression);
            string omml = WordMathMarkup.ToOmml(expression);
            OfficeXmlNode target = MathNode;
            if (!target.IsNone) {
                OfficeXmlNode authored = WordMathMarkup.ParseFragment(omml);
                Paragraph.MarkInlineEdit(target);
                WordMath.ReplaceWithExpression(target, authored);
                return this;
            }

            (OfficeXmlNode simple, List<OfficeXmlNode> runs) = _field!.CurrentNodes();
            OfficeXmlNode paragraph = Paragraph.ParagraphNode;
            OfficeXmlNode first = simple.IsNone ? runs.FirstOrDefault() : simple;
            OfficeXmlNode parent = first.Parent;
            if (runs.Any(run => run.Parent != parent)) parent = paragraph;
            OfficeXmlNode anchor = GetDirectChild(parent, first);
            if (parent.IsNone || anchor.IsNone) throw new InvalidOperationException("The EQ field is detached from its paragraph.");
            Paragraph.MarkInlineEdit(anchor);
            _math = parent.InsertBefore(WordMathMarkup.ParseFragment(omml), anchor);
            RemoveField(simple, runs);
            _field = null;
            Paragraph = WordParagraph.WrapEquation(Paragraph._document, paragraph, _math);
            return this;
        }

        /// <summary>Projects OMML to a legacy Word EQ instruction, or returns the existing EQ instruction.</summary>
        public string ToEquationFieldInstruction() => !MathNode.IsNone
            ? WordMath.ToEquationFieldInstruction(MathNode)
            : FieldInstruction ?? " EQ ";

        /// <summary>Removes the equation and its backing markup from the document.</summary>
        public void Remove() {
            OfficeXmlNode math = MathContainer.IsNone ? MathNode : MathContainer;
            if (!math.IsNone) {
                Paragraph.MarkInlineEdit(math);
                math.Remove();
            } else if (_field != null) {
                (OfficeXmlNode simple, List<OfficeXmlNode> runs) = _field.CurrentNodes();
                Paragraph.MarkInlineEdit(simple.IsNone ? runs.FirstOrDefault() : simple);
                RemoveField(simple, runs);
            }
        }

        private static void RemoveField(OfficeXmlNode simple, List<OfficeXmlNode> runs) {
            if (!simple.IsNone) simple.Remove();
            foreach (OfficeXmlNode run in runs) run.Remove();
        }

        internal OfficeXmlNode MathNode => Paragraph._document.ReadRetainedNode(_math);
        private OfficeXmlNode MathContainer => Paragraph._document.ReadRetainedNode(_mathContainer);

        internal void TransformMathText(OfficeTextCase textCase, System.Globalization.CultureInfo? culture) {
            OfficeXmlNode math = MathNode;
            if (math.IsNone) return;
            List<OfficeXmlNode> text = math.ContentDescendants(M, "t");
            IReadOnlyList<string> transformed = OfficeTextCaseTransformer.ApplySegments(
                text.Select(node => node.InnerText).ToArray(), textCase, culture);
            Paragraph.MarkInlineEdit(math);
            for (int index = 0; index < text.Count; index++) text[index].SetInnerText(transformed[index]);
        }

        internal static List<WordEquation> Collect(WordDocument document, IEnumerable<WordParagraph> paragraphs) {
            var equations = new List<WordEquation>();
            var seenParagraphs = new HashSet<OfficeXmlNode>();
            foreach (WordParagraph paragraph in paragraphs) {
                OfficeXmlNode node = paragraph.ParagraphNode;
                if (node.IsNone || !seenParagraphs.Add(node)) continue;
                foreach (WordEquationOccurrence occurrence in GetOccurrences(document, node))
                    equations.Add(occurrence.Equation);
            }
            return equations;
        }

        internal static IReadOnlyList<WordEquationOccurrence> GetOccurrences(WordDocument document, OfficeXmlNode paragraph) {
            ArgumentNullException.ThrowIfNull(document);
            if (paragraph.IsNone) return Array.Empty<WordEquationOccurrence>();

            var occurrences = new List<WordEquationOccurrence>();
            Dictionary<OfficeXmlNode, int>? childIndexes = null;
            foreach (WordEquation equation in GetVisibleEquations(document, paragraph)) {
                // Index the paragraph's children once, so placing each equation is a lookup instead of a scan.
                if (childIndexes == null) {
                    List<OfficeXmlNode> children = WordConverterNodes.ChildNodesIncludingMarkup(paragraph);
                    childIndexes = new Dictionary<OfficeXmlNode, int>(children.Count);
                    for (int index = 0; index < children.Count; index++) childIndexes[children[index]] = index;
                }
                if (equation.TryGetChildRange(childIndexes, out int startIndex, out int endIndex))
                    occurrences.Add(new WordEquationOccurrence(equation, startIndex, endIndex));
            }
            return occurrences.OrderBy(occurrence => occurrence.StartChildIndex).ToList();
        }

        internal static IReadOnlyList<WordEquationContentSegment> GetVisibleContentSegments(
            OfficeXmlNode container, IReadOnlyList<WordEquationOccurrence> occurrences,
            Func<OfficeXmlNode, bool>? includeElement = null, bool includeDeletedRevisions = false, bool includeDrawnContent = false) {
            var segments = new List<WordEquationContentSegment>();
            var emittedEquations = new HashSet<WordEquation>();
            var emittedControlArtifacts = new HashSet<OfficeXmlNode>();
            // Consecutive text of one source collects here and becomes one segment when something else follows.
            var pendingText = new StringBuilder();
            OfficeXmlNode pendingSource = default;
            AppendVisibleContentSegments(container, default, default, 0);
            FlushText();
            return segments;

            void FlushText() {
                if (pendingText.Length == 0) return;
                segments.Add(WordEquationContentSegment.FromText(pendingText.ToString(), pendingSource));
                pendingText.Clear();
            }

            void AddSegment(WordEquationContentSegment segment) {
                FlushText();
                segments.Add(segment);
            }

            void AppendVisibleContentSegments(OfficeXmlNode element, OfficeXmlNode source, OfficeXmlNode artifactControl, int depth) {
                // The tab stops of a paragraph are no tabs in its text.
                if (depth >= MaximumInlineDepth || !element.Exists ||
                    (element.NamespaceId == W && element.LocalName is "pPr" or "rPr") ||
                    (!includeDeletedRevisions && element.NamespaceId == W && element.LocalName is "del" or "moveFrom") ||
                    includeElement?.Invoke(element) == false) return;
                if ((element.NamespaceId == W && element.LocalName is "hyperlink" or "r") || WordConverterNodes.IsInlineContentControl(element)) source = element;
                if (WordConverterNodes.IsInlineContentControl(element) && HasSupportedSdtArtifact(element)) {
                    artifactControl = element;
                    // A view that draws the control also shows one that stores no text, such as a date with only its value.
                    if (includeDrawnContent && !element.ContentDescendants(W, "t").Any() && !element.ContentDescendants(W, "sym").Any() &&
                        !element.ContentDescendants(M, "oMath").Any() && emittedControlArtifacts.Add(element)) {
                        AddSegment(WordEquationContentSegment.FromRunArtifact(element, element));
                        return;
                    }
                }

                WordEquation? equation = occurrences.Select(item => item.Equation)
                    .FirstOrDefault(item => item.IsBackingElement(element));
                if (equation != null) {
                    if (emittedEquations.Add(equation))
                        AddSegment(WordEquationContentSegment.FromEquation(equation, source, element));
                    return;
                }
                if ((IsSupportedRunArtifactElement(element) || includeDrawnContent && element.NamespaceId == W && element.LocalName is "footnoteRef" or "endnoteRef") && source.Is(W, "r")) {
                    // A VML text box's frame is the artifact; its story text stays readable for readers that only take text.
                    // It is read as the run's own text is, so revisions, tabs and hyphen controls come out the same.
                    string? boxText = element.NamespaceId == OfficeXmlNamespaces.Vml && element.Elements(OfficeXmlNamespaces.Vml, "textbox").Any()
                        ? string.Concat(GetVisibleContentSegments(element, occurrences, includeElement, includeDeletedRevisions, includeDrawnContent)
                            .Select(segment => segment.Equation?.Text ?? segment.VisibleText))
                        : null;
                    AddSegment(WordEquationContentSegment.FromRunArtifact(source, element, string.IsNullOrEmpty(boxText) ? null : boxText));
                    return;
                }

                if (includeDrawnContent && element.Is(W, "sym")) {
                    if (artifactControl.IsNone) AddSegment(WordEquationContentSegment.FromRunArtifact(source, element));
                    else if (emittedControlArtifacts.Add(artifactControl)) AddSegment(WordEquationContentSegment.FromRunArtifact(artifactControl, artifactControl));
                    return;
                }

                string? text = element.NamespaceId != W ? null : element.LocalName switch {
                    "t" => element.InnerText,
                    "delText" when includeDeletedRevisions => element.InnerText,
                    "tab" or "ptab" => "\t",
                    "noBreakHyphen" => "\u2011",
                    "softHyphen" => "\u00ad",
                    _ => null
                };
                if (text != null) {
                    if (text.Length == 0) return;
                    if (artifactControl.IsNone) {
                        if (pendingText.Length > 0 && pendingSource != source) FlushText();
                        pendingSource = source;
                        pendingText.Append(text);
                    } else if (emittedControlArtifacts.Add(artifactControl)) {
                        string artifactText = string.Concat(artifactControl.ContentDescendants(W, "t")
                            .Where(node => !IsHiddenArtifactText(node, artifactControl, occurrences))
                            .Select(node => node.InnerText));
                        AddSegment(WordEquationContentSegment.FromRunArtifact(artifactControl, artifactControl,
                            artifactText.Length == 0 ? text : artifactText));
                    }
                    return;
                }

                foreach (OfficeXmlNode child in element.SelectedChildren())
                    AppendVisibleContentSegments(child, source, artifactControl, depth + 1);
            }
        }

        internal static string GetVisibleTextWithEquations(
            OfficeXmlNode container, IReadOnlyList<WordEquationOccurrence> occurrences) =>
            string.Concat(GetVisibleContentSegments(container, occurrences)
                .Select(segment => segment.Equation?.Text ?? segment.VisibleText));

        internal static WordEquation? GetFirstOccurrenceForContainer(
            WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode container) {
            OfficeXmlNode directChild = GetDirectChild(paragraph, container);
            if (directChild.IsNone) return null;
            int childIndex = WordConverterNodes.ChildNodesIncludingMarkup(paragraph).IndexOf(directChild);
            return GetOccurrences(document, paragraph)
                .FirstOrDefault(occurrence => occurrence.ContainsChildIndex(childIndex))?.Equation;
        }

        private static bool IsSupportedRunArtifactElement(OfficeXmlNode element) =>
            (element.NamespaceId == W && element.LocalName is "br" or "cr" or "footnoteReference" or "endnoteReference" or "commentReference") ||
            (element.Is(W, "drawing") && !element.ContentDescendants(W, "drawing").Any()) ||
            element.Is(OfficeXmlNamespaces.Vml, "imagedata") ||
            IsVmlShapeArtifact(element);

        // A VML shape drawn on its own, a text box's frame included: one with a picture keeps it as the artifact, and a
        // group's shapes go with it.
        private static bool IsVmlShapeArtifact(OfficeXmlNode element) =>
            element.NamespaceId == OfficeXmlNamespaces.Vml &&
            element.LocalName is "rect" or "roundrect" or "oval" or "line" or "polyline" or "shape" &&
            element.AncestorOrSelf(OfficeXmlNamespaces.Vml, "group").IsNone &&
            !element.Elements(OfficeXmlNamespaces.Vml, "imagedata").Any();

        private static bool HasSupportedSdtArtifact(OfficeXmlNode sdt) {
            OfficeXmlNode properties = sdt.WChild("sdtPr");
            return properties.Elements(WordXml.W14, "checkbox").Any() || properties.SelectedChildren()
                .Any(child => (child.NamespaceId == W && child.LocalName is "dropDownList" or "comboBox" or "date"));
        }

        internal static bool IsVisibleEquationContentContainer(OfficeXmlNode element) =>
            (element.NamespaceId == W && element.LocalName is "hyperlink" or "ins" or "moveTo") || WordConverterNodes.IsInlineContentControl(element);

        private static bool IsHiddenArtifactText(OfficeXmlNode node, OfficeXmlNode control, IReadOnlyList<WordEquationOccurrence> occurrences) {
            for (OfficeXmlNode parent = node.Parent; parent.Exists && parent != control; parent = parent.Parent) {
                if ((parent.NamespaceId == W && parent.LocalName is "del" or "moveFrom") || occurrences.Any(item => item.Equation.IsBackingElement(parent)))
                    return true;
            }
            return false;
        }

        // Format adapters select the equation itself without excluding its
        // enclosing hyperlink or content control and their unrelated siblings.
        internal bool IsBackingElement(OfficeXmlNode element) {
            OfficeXmlNode math = MathNode;
            if (!math.IsNone) return element == math || element == MathContainer;
            if (_field == null) return false;
            (OfficeXmlNode simple, List<OfficeXmlNode> runs) = _field.CurrentNodes();
            return !simple.IsNone ? element == simple : runs.Contains(element);
        }

        private static IEnumerable<WordEquation> GetVisibleEquations(WordDocument document, OfficeXmlNode paragraph) {
            var candidates = new List<(int Order, WordEquation Equation)>();
            var fieldStack = new List<(int Order, List<OfficeXmlNode> Runs)>();
            int order = 0;

            foreach (OfficeXmlNode element in EnumerateVisibleInlineContent(paragraph, 0)) {
                int elementOrder = order++;
                if (IsMath(element)) {
                    var equation = new WordEquation(WordParagraph.WrapEquation(document, paragraph, element), element);
                    candidates.Add((elementOrder, equation));
                } else if (element.Is(W, "fldSimple")) {
                    AddField(elementOrder, element, null);
                } else {
                    foreach ((int _, List<OfficeXmlNode> runs) in fieldStack) runs.Add(element);
                    string? marker = element.WChild("fldChar").Attribute(W, "fldCharType");
                    if (marker == "begin") {
                        if (fieldStack.Count >= MaximumInlineDepth) break;
                        fieldStack.Add((elementOrder, new List<OfficeXmlNode> { element }));
                    } else if (marker == "end" && fieldStack.Count > 0) {
                        (int fieldOrder, List<OfficeXmlNode> fieldRuns) = fieldStack[fieldStack.Count - 1];
                        fieldStack.RemoveAt(fieldStack.Count - 1);
                        AddField(fieldOrder, default, fieldRuns);
                    }
                }
            }

            return candidates.OrderBy(candidate => candidate.Order).Select(candidate => candidate.Equation);

            void AddField(int fieldOrder, OfficeXmlNode simple, List<OfficeXmlNode>? runs) {
                var field = new WordField(document, paragraph, simple, runs);
                if (field.FieldType == WordFieldType.EQ)
                    candidates.Add((fieldOrder, new WordEquation(WordParagraph.WrapField(document, paragraph, simple, runs), field)));
            }
        }

        private static bool IsMath(OfficeXmlNode element) =>
            element.NamespaceId == M && element.LocalName is "oMath" or "oMathPara";

        private static IEnumerable<OfficeXmlNode> EnumerateVisibleInlineContent(OfficeXmlNode container, int depth) {
            if (depth >= MaximumInlineDepth) yield break;
            // A view that shows revisions, such as a markup PDF export, also finds equations inside deletions.
            bool includeDeleted = WordOwnedParagraphs.IncludesDeletedRevisions;
            foreach (OfficeXmlNode child in container.SelectedChildren()) {
                if (!includeDeleted && child.NamespaceId == W && child.LocalName is "del" or "moveFrom") continue;
                if ((child.NamespaceId == W && child.LocalName is "r" or "fldSimple") || IsMath(child)) {
                    yield return child;
                } else {
                    foreach (OfficeXmlNode nested in EnumerateVisibleInlineContent(child, depth + 1)) yield return nested;
                }
            }
        }

        private bool TryGetChildRange(Dictionary<OfficeXmlNode, int> childIndexes, out int startIndex, out int endIndex) {
            OfficeXmlNode first = MathContainer.IsNone ? MathNode : MathContainer;
            OfficeXmlNode last = first;
            if (_field != null) {
                (OfficeXmlNode simple, List<OfficeXmlNode> runs) = _field.CurrentNodes();
                first = simple.IsNone ? runs.FirstOrDefault() : simple;
                last = simple.IsNone ? runs.LastOrDefault() : simple;
            }
            OfficeXmlNode paragraph = Paragraph.ParagraphNode;
            startIndex = childIndexes.TryGetValue(GetDirectChild(paragraph, first), out int start) ? start : -1;
            endIndex = childIndexes.TryGetValue(GetDirectChild(paragraph, last), out int end) ? end : -1;
            return startIndex >= 0 && endIndex >= startIndex;
        }

        internal static OfficeXmlNode GetDirectChild(OfficeXmlNode parent, OfficeXmlNode element) {
            if (parent.IsNone) return default;
            for (int depth = 0; element.Exists && depth < MaximumInlineDepth; depth++, element = element.Parent) {
                if (element.Parent == parent) return element;
            }
            return default;
        }
    }

    internal sealed class WordEquationOccurrence {
        internal WordEquationOccurrence(WordEquation equation, int startChildIndex, int endChildIndex) {
            Equation = equation;
            StartChildIndex = startChildIndex;
            EndChildIndex = endChildIndex;
        }

        internal WordEquation Equation { get; }
        internal int StartChildIndex { get; }
        internal int EndChildIndex { get; }

        internal bool ContainsChildIndex(int childIndex) =>
            childIndex >= StartChildIndex && childIndex <= EndChildIndex;
    }

    internal sealed class WordEquationContentSegment {
        private WordEquationContentSegment(string? text, WordEquation? equation, OfficeXmlNode source,
            OfficeXmlNode artifact, string? artifactVisibleText = null) {
            Text = text;
            Equation = equation;
            SourceElement = source;
            ArtifactElement = artifact;
            ArtifactVisibleText = artifactVisibleText;
        }

        internal string? Text { get; }
        internal WordEquation? Equation { get; }
        internal OfficeXmlNode SourceElement { get; }
        internal OfficeXmlNode ArtifactElement { get; }
        internal string? ArtifactVisibleText { get; }
        /// <summary>The element an equation segment was read from, such as its <c>m:oMath</c>, for checks on its ancestors.</summary>
        internal OfficeXmlNode EquationElement { get; private set; }
        internal bool IsRunArtifact => ArtifactElement.Exists;
        internal string VisibleText => Text ?? (!IsRunArtifact ? string.Empty
            : (ArtifactElement.NamespaceId == W && ArtifactElement.LocalName is "br" or "cr") ? "\n" : ArtifactVisibleText ?? string.Empty);

        internal WordParagraph CreateSourceParagraph(WordDocument document, OfficeXmlNode paragraph, WordParagraph fallback) {
            if (!SourceElement.IsModelElement()) return fallback;
            if (SourceElement.Is(W, "hyperlink")) return WordParagraph.WrapHyperlink(document, paragraph, SourceElement);
            WordParagraph source;
            if (WordConverterNodes.IsInlineContentControl(SourceElement)) {
                source = WordParagraph.WrapContentControl(document, paragraph, SourceElement);
            } else if (SourceElement.Is(W, "r")) {
                source = WordParagraph.Wrap(document, paragraph, SourceElement);
            } else {
                return fallback;
            }
            for (OfficeXmlNode ancestor = SourceElement.Parent; ancestor.Exists && ancestor != paragraph; ancestor = ancestor.Parent) {
                if (!ancestor.Is(W, "hyperlink") || !ancestor.IsModelElement()) continue;
                source.SetInlineHyperlink(ancestor);
                break;
            }
            return source;
        }

        private const int W = OfficeXmlNamespaces.WordprocessingML;
        internal static WordEquationContentSegment FromText(string text, OfficeXmlNode source) => new(text, null, source, default);
        internal static WordEquationContentSegment FromEquation(WordEquation equation, OfficeXmlNode source, OfficeXmlNode element) =>
            new(null, equation, source, default) { EquationElement = element };
        internal static WordEquationContentSegment FromRunArtifact(OfficeXmlNode source, OfficeXmlNode artifact,
            string? visibleText = null) => new(null, null, source, artifact, visibleText);
    }
}
