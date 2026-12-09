using OfficeIMO.OpenXml.Internal;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Why a piece of visible text cannot be edited as plain run text.</summary>
    [Flags]
    internal enum WordTextHazard {
        None = 0,
        /// <summary>Text is a field result; a field refresh would overwrite an edit.</summary>
        Field = 1,
        /// <summary>Text belongs to a tracked insertion or move.</summary>
        TrackedChange = 2,
        /// <summary>Text comes from an equation, drawing, embedded object or other non-run content.</summary>
        Opaque = 4
    }

    /// <summary>One visible piece of paragraph text and the element that produces it.</summary>
    internal sealed class WordTextAtom {
        internal WordTextAtom(OfficeXmlNode element, OfficeXmlNode run, int start, int length, WordTextHazard hazard) {
            Element = element;
            Run = run;
            Start = start;
            Length = length;
            Hazard = hazard;
        }

        /// <summary>The <c>w:t</c>, tab, break or opaque element producing the text.</summary>
        internal OfficeXmlNode Element { get; }

        /// <summary>The run holding <see cref="Element"/>; <c>null</c> for content outside runs, such as equations.</summary>
        internal OfficeXmlNode Run { get; }

        internal int Start { get; }
        internal int Length { get; }
        internal int End => Start + Length;
        internal WordTextHazard Hazard { get; }

        /// <summary>The run, or the element itself when it is not inside a run.</summary>
        internal OfficeXmlNode InlineNode => Run.IsNone ? Element : Run;
    }

    /// <summary>
    /// The visible text of one paragraph, with each character traced to the element that produces it.
    /// Deleted text, field instructions and hidden comment references are not visible text.
    /// </summary>
    internal sealed class WordTextMap {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private const int MaximumInlineDepth = 256;

        private WordTextMap(OfficeXmlNode paragraph, string text, List<WordTextAtom> atoms) {
            Paragraph = paragraph;
            Text = text;
            Atoms = atoms;
        }

        internal OfficeXmlNode Paragraph { get; }
        internal string Text { get; }
        internal IReadOnlyList<WordTextAtom> Atoms { get; }

        /// <summary>Returns the atom holding the character at <paramref name="offset"/>.</summary>
        internal WordTextAtom? AtomAt(int offset) {
            foreach (WordTextAtom atom in Atoms) {
                if (atom.Length > 0 && atom.Start <= offset && offset < atom.End) return atom;
            }
            return null;
        }

        /// <summary>Builds the map with any fields left open by earlier paragraphs.</summary>
        internal static WordTextMap Build(OfficeXmlNode paragraph, int? enteringFieldDepth = null) {
            int fieldDepth = enteringFieldDepth ?? (StartsInsideFieldResult(paragraph) ? 1 : 0);
            var builder = new Builder(fieldDepth);
            builder.Walk(paragraph, WordTextHazard.None, depth: 0);
            return new WordTextMap(paragraph, builder.Text.ToString(), builder.Atoms);
        }

        /// <summary>Counts the fields open at the start of every paragraph of a story in one pass.</summary>
        internal static void GetEnteringFieldDepths(OfficeXmlNode storyRoot, Dictionary<OfficeXmlNode, int> depths) {
            int depth = 0;
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(storyRoot)) {
                if (element.Is(W, "p")) depths[element] = depth;
                else if (element.Is(W, "fldChar")) depth = Apply(element, depth);
            }
        }

        private static int Apply(OfficeXmlNode field, int depth) => field.WAttr("fldCharType") switch {
            "begin" => depth + 1,
            "end" when depth > 0 => depth - 1,
            _ => depth
        };

        /// <summary>Finds the unmatched separator or end marker of a field started in an earlier paragraph.</summary>
        private static bool StartsInsideFieldResult(OfficeXmlNode paragraph) {
            int open = 0;
            foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (!element.Is(W, "fldChar")) continue;
                string? type = element.WAttr("fldCharType");
                if (open == 0 && type is "separate" or "end") return true;
                open = Apply(element, open);
            }
            return false;
        }

        internal static bool IsPlainRunContent(OfficeXmlNode child) =>
            child.NamespaceId == W && child.LocalName is "tab" or "ptab" or "br" or "cr" or "noBreakHyphen" or "softHyphen" or "lastRenderedPageBreak";

        private sealed class Builder {
            internal readonly StringBuilder Text = new();
            internal readonly List<WordTextAtom> Atoms = new();
            private int _fieldDepth;

            internal Builder(int fieldDepth) => _fieldDepth = fieldDepth;

            internal void Walk(OfficeXmlNode parent, WordTextHazard inherited, int depth) {
                if (depth >= MaximumInlineDepth) throw new InvalidDataException("Word inline text exceeds the supported depth.");
                for (OfficeXmlNode child = parent.FirstChild; !child.IsNone; child = child.NextSibling) {
                    if (child.NamespaceId == W) {
                        switch (child.LocalName) {
                            case "r":
                                AddRun(child, inherited);
                                continue;
                            case "fldSimple":
                                Walk(child, inherited | WordTextHazard.Field, depth + 1);
                                continue;
                            case "ins":
                            case "moveTo":
                                Walk(child, inherited | WordTextHazard.TrackedChange, depth + 1);
                                continue;
                            case "sdt":
                                if (child.Child(W, "sdtPr").Elements(WordXml.W14, "checkbox").Any()) continue;
                                Walk(child.Child(W, "sdtContent"), inherited, depth + 1);
                                continue;
                            case "hyperlink":
                            case "customXml":
                            case "smartTag":
                                Walk(child, inherited, depth + 1);
                                continue;
                        }
                    }

                    if (child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent") ||
                        child.NamespaceId == OfficeXmlNamespaces.Math) {
                        AddAtom(child, default, WordParagraph.ReadVisibleText(child), inherited | WordTextHazard.Opaque);
                    }
                }
            }

            private void AddRun(OfficeXmlNode run, WordTextHazard inherited) {
                if (WordParagraph.IsHiddenCommentReferenceRun(run)) return;
                bool hasField = !run.Child(W, "fldChar").IsNone;
                for (OfficeXmlNode child = run.FirstChild; !child.IsNone; child = child.NextSibling) {
                    if (child.LocalName == "extLst") continue;
                    if (child.NamespaceId == W) {
                        switch (child.LocalName) {
                            case "rPr":
                            case "instrText":
                            case "delInstrText":
                            case "delText":
                            case "commentReference":
                            case "lastRenderedPageBreak":
                                continue;
                            case "fldChar":
                                _fieldDepth = Apply(child, _fieldDepth);
                                continue;
                        }
                    }

                    WordTextHazard hazard = inherited;
                    if (hasField || _fieldDepth > 0) hazard |= WordTextHazard.Field;
                    if (!child.Is(W, "t") && !IsPlainRunContent(child)) hazard |= WordTextHazard.Opaque;
                    AddAtom(child, run, WordParagraph.ReadVisibleText(child), hazard);
                }
            }

            private void AddAtom(OfficeXmlNode element, OfficeXmlNode run, string text, WordTextHazard hazard) {
                Atoms.Add(new WordTextAtom(element, run, Text.Length, text.Length, hazard));
                Text.Append(text);
            }
        }
    }
}
