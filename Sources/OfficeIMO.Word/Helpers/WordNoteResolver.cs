using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Resolves referenced ordinary note bodies independently of their numeric identifiers.</summary>
    internal static class WordNoteResolver {
        internal static long? ReferenceId(OfficeXmlNode reference) => ParseInt64(reference.WAttr("id"));

        internal static string Relationship(string name) => name == "footnote"
            ? WordPackageView.FootnotesRelationshipType : WordPackageView.EndnotesRelationshipType;

        internal static OfficeXmlNode Find(WordDocument document, string name, long? id) {
            if (!id.HasValue) return default;
            WordPartView? part = WordPackageView.For(document).Main?.FirstPart(Relationship(name));
            if (part == null) return default;
            OfficeXmlNode story = part.RootNamed(W, name + "s");
            OfficeXmlNode note = story.ModelChildren(name).FirstOrDefault(candidate => ReferenceId(candidate) == id && IsOrdinary(candidate));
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
