using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordParagraph {
        private const string NormalizedLineFeed = "\n";
        internal static readonly char[] SimpleRunUnsupportedCharacters = ['\r', '\n', '\t', NonTextBreakPlaceholder];

        // Non text-wrapping breaks (for example, page or column breaks) are surfaced as the Unicode line
        // separator so that they remain discoverable during text operations and can be restored exactly.
        private const char NonTextBreakPlaceholder = '\u2028';

        /// <summary>
        /// Gets or sets the text for this run.
        /// Text-wrapping breaks (<c>null</c> or <c>textWrapping</c>) are surfaced as <c>"\n"</c>
        /// in the returned string so callers receive the same representation on every platform. The setter
        /// accepts any mix of <c>"\r\n"</c>, <c>"\r"</c>, or <c>"\n"</c> and normalizes them to
        /// <c>"\n"</c> before updating the OpenXML elements. Non text-wrapping breaks—such as page or column
        /// breaks—are represented using the Unicode line separator character (<c>'\u2028'</c>) so that text
        /// operations (for example find/replace) can preserve their positions. When the text is modified those
        /// breaks are re-inserted at their original locations. Text written to a run without such breaks keeps
        /// U+2028 as a literal character.
        /// Imported text nodes honor <c>xml:space</c>: insignificant XML whitespace at either edge
        /// is omitted unless the node declares <c>preserve</c>. Reading text preserves source XML.
        /// </summary>
        public string Text {
            get {
                OfficeXmlNode equation = InlineEquationNode;
                if (!equation.IsNone) return OfficeMathText.GetText(equation);
                OfficeXmlNode run = VisibleRunNode.IsNone ? InlineRunNode : VisibleRunNode;
                if (!run.IsNone) {
                    if (run.Tree is { } tree && WordOwnedText.TryRead(tree, run.Node, out string text)) return text;
                    return ReadVisibleText(run);
                }
                if (!InlineControl.IsNone) {
                    return InlineControlProperties.Elements(WordXml.W14, "checkbox").Any()
                        ? string.Empty : ReadVisibleText(InlineControl);
                }
                OfficeXmlNode link = InlineHyperlinkNode;
                if (!link.IsNone) return ReadVisibleText(link);
                if (Field is not { } fieldValue) return string.Empty;
                (OfficeXmlNode simple, List<OfficeXmlNode> runs) = fieldValue.CurrentNodes();
                return simple.IsNone ? ReadComplexFieldResultText(runs) : ReadVisibleText(simple);
            }
            set {
                OfficeXmlNode equation = InlineEquationNode;
                if (!equation.IsNone) {
                    MarkInlineEdit(equation);
                    WordMath.SetText(equation, value);
                    return;
                }
                OfficeXmlNode run = ResolveTextSetterRun(out IReadOnlyList<OfficeXmlNode>? sourceRuns);
                MarkInlineEdit(run);
                if (VisibleRunSourceChildren != null) {
                    WordComplexFieldRunVisibility before = WordComplexFieldRunVisibility.BeforeRun(ParagraphNode, run);
                    var current = new WordComplexFieldRunVisibility(before.CurrentState);
                    if (current.GetVisibleRun(run, out var children).IsNone)
                        throw new InvalidOperationException("The run is no longer visible.");
                    WordOwnedText.Write(run, value ?? string.Empty, sourceChildren: children);
                    OfficeXmlNode visible = before.GetVisibleRun(run, out var updated);
                    VisibleRunNode = visible == run ? default : visible;
                    VisibleRunSourceChildren = updated;
                } else if (_document.RecordsRevisions) {
                    WriteTrackedText(run, value ?? string.Empty, sourceRuns);
                    MarkRightToLeftRun(run);
                } else {
                    WordOwnedText.Write(run, value ?? string.Empty, sourceRuns);
                    MarkRightToLeftRun(run);
                }
                ApplyDefaultTableNumberAlignment();
            }
        }

        /// <summary>
        /// Replaces run text as a tracked change: the old text is kept as deleted text before the run and the run with the
        /// new text is marked inserted. Text the current author inserted is replaced in place; replacing field results
        /// isn't recorded.
        /// </summary>
        private void WriteTrackedText(OfficeXmlNode run, string value, IReadOnlyList<OfficeXmlNode>? sourceRuns) {
            IReadOnlyList<OfficeXmlNode> runs = sourceRuns ?? new[] { run };
            if (WordRevisionRecorder.HasFieldMarkup(runs) ||
                runs.All(source => WordRevisionRecorder.IsOwnInsertion(_document, source))) {
                WordOwnedText.Write(run, value, sourceRuns);
                return;
            }
            string current = string.Concat(runs.Select(source =>
                source.Tree is { } tree && WordOwnedText.TryRead(tree, source.Node, out string text) ? text : ReadVisibleText(source)));
            if (string.Equals(current, value.Replace("\r\n", "\n").Replace('\r', '\n'), StringComparison.Ordinal)) return;
            OfficeXmlNode deleted = WordRevisionRecorder.CaptureReplacedText(_document, runs);
            HashSet<OfficeXmlNode> leading = KeptContentBeforeText(run);
            WordOwnedText.Write(run, value, sourceRuns);
            if (!deleted.IsNone) run.Parent.InsertBefore(deleted, run);
            if (value.Length > 0) {
                KeepUnchangedContentOutsideInsertion(run, deleted.IsNone ? run : deleted, leading);
                WordRevisionRecorder.MarkInserted(_document, run);
            }
        }

        private static bool IsKeptContent(OfficeXmlNode child) => !(child.NamespaceId == W &&
            child.LocalName is "rPr" or "t" or "tab" or "ptab" or "br" or "cr" or "noBreakHyphen" or "softHyphen" or "extLst");

        /// <summary>The content a text edit keeps, such as a symbol or picture, that comes before the run's text.</summary>
        private static HashSet<OfficeXmlNode> KeptContentBeforeText(OfficeXmlNode run) {
            var leading = new HashSet<OfficeXmlNode>();
            foreach (OfficeXmlNode child in run.Elements()) {
                if (child.Is(W, "rPr") || child.Is(W, "extLst")) continue;
                if (!IsKeptContent(child)) break;
                leading.Add(child);
            }
            return leading;
        }

        /// <summary>
        /// Moves what the text edit kept, such as pictures and note references, into runs of their own, so rejecting the
        /// insertion removes only the new text. Content that came before the old text goes before the deleted text, and
        /// the rest after the inserted text, so both accepting and rejecting keep the original order.
        /// </summary>
        private static void KeepUnchangedContentOutsideInsertion(OfficeXmlNode run, OfficeXmlNode deletedText, HashSet<OfficeXmlNode> leading) {
            List<OfficeXmlNode> kept = run.Elements().Where(IsKeptContent).ToList();
            if (kept.Count == 0) return;
            List<OfficeXmlNode> before = kept.Where(leading.Contains).ToList();
            List<OfficeXmlNode> after = kept.Where(child => !leading.Contains(child)).ToList();
            if (before.Count > 0) run.Parent.InsertBefore(UnchangedRun(before), deletedText);
            if (after.Count > 0) run.Parent.InsertBefore(UnchangedRun(after), run.NextSibling);

            OfficeXmlNode UnchangedRun(List<OfficeXmlNode> content) {
                OfficeXmlNode unchanged = run.CreateElement(W, "r");
                OfficeXmlNode properties = run.WChild("rPr");
                if (!properties.IsNone) unchanged.Append(properties.Clone());
                foreach (OfficeXmlNode child in content) {
                    child.Remove();
                    unchanged.Append(child);
                }
                return unchanged;
            }
        }

        private OfficeXmlNode ResolveTextSetterRun(out IReadOnlyList<OfficeXmlNode>? sourceRuns) {
            sourceRuns = null;
            OfficeXmlNode run = InlineRunNode;
            if (!run.IsNone) return run;

            if (!InlineControl.IsNone) {
                OfficeXmlNode content = WordStructuredDocumentTag.Child(InlineControl, "sdtContent", create: true);
                return ResolveContainerRun(content, out sourceRuns);
            }

            OfficeXmlNode link = InlineHyperlinkNode;
            if (!link.IsNone) return ResolveContainerRun(link, out sourceRuns);

            if (Field is { } fieldValue) {
                (OfficeXmlNode simple, List<OfficeXmlNode> runs) = fieldValue.CurrentNodes();
                if (!simple.IsNone) return ResolveContainerRun(simple, out sourceRuns);
                if (runs.Count > 0) {
                    sourceRuns = GetComplexFieldResultRunNodes(runs);
                    return sourceRuns[0];
                }
            }

            EnsureInlineRun();
            return InlineRunNode;
        }

        private static OfficeXmlNode ResolveContainerRun(OfficeXmlNode container, out IReadOnlyList<OfficeXmlNode>? sourceRuns) {
            OfficeXmlNode paragraph = container.Ancestor(W, "p");
            List<OfficeXmlNode> runs = WordStoryContent.Descendants(container).Where(node =>
                node.Is(W, "r") && node.Ancestor(W, "p") == paragraph && !node.Ancestors()
                    .Any(ancestor => ancestor.NamespaceId == W && ancestor.LocalName is "del" or "moveFrom")).ToList();
            sourceRuns = runs.Count > 0 ? runs : null;
            return runs.Count > 0 ? runs[0] : InsertBeforeTerminalExtension(container, container.CreateElement(W, "r"));
        }

        private static IReadOnlyList<OfficeXmlNode> GetComplexFieldResultRunNodes(IReadOnlyList<OfficeXmlNode> runs) {
            var resultRuns = new List<OfficeXmlNode>();
            bool inOuterResult = false;
            int fieldDepth = 0;

            foreach (OfficeXmlNode run in runs) {
                bool includeRun = false;
                foreach (OfficeXmlNode child in run.SelectedChildren()) {
                    if (child.Is(W, "fldChar")) {
                        string? fieldCharType = child.WAttr("fldCharType");
                        if (fieldCharType == "begin") {
                            fieldDepth++;
                            continue;
                        }

                        if (fieldCharType == "separate" && fieldDepth == 1) {
                            inOuterResult = true;
                            continue;
                        }

                        if (fieldCharType == "end" && fieldDepth > 0) {
                            if (fieldDepth == 1) {
                                inOuterResult = false;
                            }

                            fieldDepth--;
                            if (fieldDepth == 0) {
                                break;
                            }
                        }

                        continue;
                    }

                    if (inOuterResult && fieldDepth == 1) {
                        includeRun = true;
                    }
                }

                if (includeRun) {
                    resultRuns.Add(run);
                }
            }

            return resultRuns.Count > 0 ? resultRuns : runs;
        }

        private static readonly char[] XmlTextEdgeWhitespace = { ' ', '\t', '\r', '\n' };
        private const int MaximumVisibleTextDepth = 256;

        internal static string ReadVisibleText(OfficeXmlNode element) {
            if (element.Is(W, "t")) return ReadWordprocessingText(element);
            if (element.Is(W, "r")) {
                OfficeXmlNode child = element.FirstChild;
                if (child.Is(W, "rPr")) child = child.NextSibling;
                if (child.Is(W, "t") && child.NextSibling.IsNone) return ReadWordprocessingText(child);
            }
            var builder = new StringBuilder();
            AppendVisibleText(builder, element);
            return builder.ToString();
        }

        internal static string NormalizeWordprocessingText(string text, bool preserveWhitespace) =>
            preserveWhitespace ? text : text.Trim(XmlTextEdgeWhitespace);

        private static string ReadWordprocessingText(OfficeXmlNode text) =>
            NormalizeWordprocessingText(text.InnerText, text.Attribute(OfficeXmlNamespaces.Xml, "space") == "preserve");

        private static void AppendVisibleText(StringBuilder builder, OfficeXmlNode element,
            IDictionary<int, WordBreakType>? nonTextBreaks = null, Action<OfficeXmlNode, int>? observeElement = null, int depth = 0, bool textBoxes = true) {
            if (element.IsNone || element.LocalName == "extLst" || !element.IsModelElement()) return;
            if (element.Tree != null && !WordXml.IsWordStoryMarkup(element)) return;
            if (!textBoxes && element.IsW("txbxContent")) return;
            if (depth >= MaximumVisibleTextDepth) throw new InvalidDataException("Word inline text exceeds the supported depth.");
            observeElement?.Invoke(element, builder.Length);
            if (element.NamespaceId == W) {
                switch (element.LocalName) {
                    case "r" when IsHiddenCommentReferenceRun(element):
                    case "commentReference":
                    case "instrText":
                    case "fldChar":
                    case "del":
                    case "moveFrom":
                        return;
                    case "t":
                        builder.Append(ReadWordprocessingText(element));
                        return;
                    case "tab":
                    case "ptab":
                        builder.Append('\t');
                        return;
                    case "cr":
                        builder.Append(NormalizedLineFeed);
                        return;
                    case "noBreakHyphen":
                        builder.Append('\u2011');
                        return;
                    case "softHyphen":
                        builder.Append('\u00ad');
                        return;
                    case "br":
                        string? type = element.Attribute(W, "type");
                        bool textWrapping = type == null || type == "textWrapping";
                        if (!textWrapping && nonTextBreaks != null)
                            nonTextBreaks[builder.Length] = type == "page" ? WordBreakType.Page : WordBreakType.Column;
                        builder.Append(textWrapping ? NormalizedLineFeed : NonTextBreakPlaceholder);
                        return;
                }
            }
            if (element.NamespaceId == OfficeXmlNamespaces.Math) {
                builder.Append(element.LocalName == "t" ? element.InnerText : OfficeMathText.GetText(element));
                return;
            }
            // Grouped drawings own their labels.
            if (element.Is(OfficeXmlNamespaces.Vml, "group") || element.Is(WordXml.Wpg, "wgp") ||
                element.Is(WordXml.Wpg, "grpSp")) return;

            if (element.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent"))
                element = WordAlternateContentResolver.SelectBranch(element);
            for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling)
                AppendVisibleText(builder, child, nonTextBreaks, observeElement, depth + 1, textBoxes);
        }

        internal static bool IsHiddenCommentReferenceRun(OfficeXmlNode run) =>
            !run.Child(W, "commentReference").IsNone && run.Child(W, "rPr").Child(W, "vanish").OnOff() == true;

        private static string ReadComplexFieldResultText(IEnumerable<OfficeXmlNode> runs, IDictionary<int, WordBreakType>? nonTextBreaks = null) {
            var builder = new StringBuilder();
            foreach (OfficeXmlNode child in WordComplexFieldRunVisibility.EnumerateResultChildren(runs))
                AppendVisibleText(builder, child, nonTextBreaks);
            return builder.ToString();
        }
    }
}
