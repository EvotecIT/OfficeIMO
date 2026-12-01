using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Xml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Resolves referenced ordinary note bodies independently of their numeric identifiers.</summary>
    internal static class WordNoteResolver {
        internal static long? ReferenceId(OfficeXmlNode reference) => reference.WAttr("id") is { } id ? XmlConvert.ToInt64(id) : null;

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

        /// <summary>Distinguishes ordinary notes, whose type defaults to normal, from special separator stories.</summary>
        internal static bool IsOrdinary(FootnoteEndnoteType note) => IsOrdinary(OfficeXmlNode.FromSdk(note));

        /// <summary>Whether a <c>w:footnote</c> or <c>w:endnote</c> is an ordinary note; a type the SDK doesn't parse throws as it does.</summary>
        internal static bool IsOrdinary(OfficeXmlNode note) {
            string? type = note.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML, "type");
            switch (type) {
                case null: case "normal":
                    return true;
                case "separator": case "continuationSeparator": case "continuationNotice":
                    return false;
                default:
                    throw new FormatException("The text value is not a valid enumeration value.");
            }
        }

        /// <summary>Finds an ordinary footnote for a present identifier; zero is a valid identifier.</summary>
        internal static Footnote? FindFootnote(MainDocumentPart? mainPart, long? referenceId) {
            if (!referenceId.HasValue) return null;
            return mainPart?.FootnotesPart?.Footnotes?.Elements<Footnote>()
                .FirstOrDefault(note => note.Id?.Value == referenceId.Value && IsOrdinary(note));
        }

        /// <summary>Finds an ordinary endnote for a present identifier; zero is a valid identifier.</summary>
        internal static Endnote? FindEndnote(MainDocumentPart? mainPart, long? referenceId) {
            if (!referenceId.HasValue) return null;
            return mainPart?.EndnotesPart?.Endnotes?.Elements<Endnote>()
                .FirstOrDefault(note => note.Id?.Value == referenceId.Value && IsOrdinary(note));
        }

    }
}
