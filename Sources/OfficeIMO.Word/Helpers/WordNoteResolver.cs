using System.Globalization;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Resolves referenced ordinary note bodies independently of their numeric identifiers.</summary>
    internal static class WordNoteResolver {
        internal static long? ReferenceId(OfficeXmlNode reference) => ParseInt64(reference.WAttr("id"));

        internal static string Relationship(string name) => name == "footnote"
            ? WordPackageView.FootnotesRelationshipType : WordPackageView.EndnotesRelationshipType;

        private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> NotesById = new();

        internal static OfficeXmlNode Find(WordDocument document, string name, long? id) {
            if (!id.HasValue) return default;
            WordPartView? part = WordPackageView.For(document).Main?.FirstPart(Relationship(name));
            if (part == null) return default;
            OfficeXmlNode story = part.RootNamed(W, name + "s");
            OfficeXmlNode note = default;
            if (story.Tree is { } notes) {
                string key = id.Value.ToString(CultureInfo.InvariantCulture);
                List<OfficeXmlNode> matches = NotesById.GetValue(notes, _ => new WordElementIndex((index, element) => {
                    if ((element.Is(W, "footnote") || element.Is(W, "endnote")) && ReferenceId(element) is long number)
                        index.Add(number.ToString(CultureInfo.InvariantCulture), element);
                })).Find(notes, key);
                matches.RemoveAll(candidate => candidate.Parent != story || !candidate.Is(W, name) || !candidate.IsModelElement() || !IsOrdinary(candidate));
                // Two notes with one id are damage; the first one in the part wins.
                note = matches.Count < 2 ? matches.FirstOrDefault() : story.ModelChildren(name).First(matches.Contains);
            }
            if (note.Tree is { } tree && document._ownedModel != null) document.RegisterRunningStory(part.PartName, tree);
            return note;
        }

        /// <summary>
        /// Whether a <c>w:footnote</c> or <c>w:endnote</c> is an ordinary note, whose type defaults to normal. Separator,
        /// continuation separator and continuation notice stories return false; an unrecognized type is ignored.
        /// </summary>
        internal static bool IsOrdinary(OfficeXmlNode note) {
            string? type = note.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML, "type");
            return type is not ("separator" or "continuationSeparator" or "continuationNotice");
        }

    }
}
