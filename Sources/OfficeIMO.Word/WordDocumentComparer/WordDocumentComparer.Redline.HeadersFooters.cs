using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Headers and footers the source has and the target dropped. Word keeps them in its redline with their whole content
    // tracked as deleted, so the pages still show what was removed and rejecting the changes brings them back.
    public static partial class WordDocumentComparer {
        // One copier per redline, so a header or footer several sections refer to is copied once.
        private static readonly ConditionalWeakTable<OfficeXmlTree, WordPackagePartCopier> SourceStoryCopiers = new();

        /// <summary>
        /// Copies the header or footer a source section refers to into the redline and returns the target's relationship
        /// id for it, or null when the reference doesn't name a header or footer of the source.
        /// </summary>
        private static string? CopySectionStory(WordPartView sourceMain, WordPartView targetMain, OfficeXmlNode reference) {
            bool header = reference.Is(W, "headerReference");
            if (!header && !reference.Is(W, "footerReference")) return null;
            string relationshipType = header ? WordPackageView.HeaderRelationshipType : WordPackageView.FooterRelationshipType;
            if (reference.Attribute(OfficeXmlNamespaces.Relationships, "id") is not { Length: > 0 } relationshipId ||
                !string.Equals(sourceMain.PartRelationshipType(relationshipId), relationshipType, StringComparison.Ordinal)) {
                return null;
            }
            return CopySourcePart(sourceMain, targetMain, relationshipId);
        }

        /// <summary>
        /// Copies the part <paramref name="relationshipId"/> of <paramref name="sourcePart"/> names, with the parts it
        /// refers to, into the redline and returns <paramref name="targetPart"/>'s relationship id for it, or null when
        /// the id doesn't name a part of the source.
        /// </summary>
        private static string? CopySourcePart(WordPartView sourcePart, WordPartView targetPart, string relationshipId) {
            if (sourcePart.PartRelationshipType(relationshipId) is not { Length: > 0 } relationshipType ||
                sourcePart.GetPartById(relationshipId) is not { } part ||
                targetPart.Package.Main?.Root.Tree is not { } tree) {
                return null;
            }

            if (!SourceStoryCopiers.TryGetValue(tree, out WordPackagePartCopier? copier)) {
                copier = new WordPackagePartCopier(sourcePart.Package.OwnedPackage, targetPart.Package.OwnedPackage);
                SourceStoryCopiers.Add(tree, copier);
            }
            return targetPart.AddPartRelationship(relationshipType, copier.Copy(part.PartName));
        }

        /// <summary>
        /// Copies each header and footer the source's last section refers to, for a page type the target's last section has
        /// none for, into the target with its content tracked as deleted, and refers to it from that section.
        /// </summary>
        private static void AddRemovedHeadersAndFooters(WordPackageView source, WordPackageView target, WordComparisonOptions options) {
            WordPartView? sourceMain = source.Main;
            WordPartView? targetMain = target.Main;
            OfficeXmlNode sourceSection = BodyOf(sourceMain).Children(W, "sectPr").ToList().LastOrDefault();
            OfficeXmlNode targetSection = BodyOf(targetMain).Children(W, "sectPr").ToList().LastOrDefault();
            if (sourceMain == null || targetMain == null || sourceSection.IsNone || targetSection.IsNone) return;

            var existing = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode reference in targetSection.Children().ToList()) {
                if (reference.NamespaceId == W && reference.LocalName is "headerReference" or "footerReference") {
                    existing.Add(reference.LocalName + ":" + (GetHeaderFooterReferenceType(reference) ?? "default"));
                }
            }

            DateTime date = options.RevisionDate ?? DateTime.Now;
            OfficeXmlNode firstReferenceOrSetting = targetSection.FirstChild;
            foreach (OfficeXmlNode reference in sourceSection.Children().ToList()) {
                if (reference.NamespaceId != W || reference.LocalName is not ("headerReference" or "footerReference")) continue;
                string type = GetHeaderFooterReferenceType(reference) ?? "default";
                bool header = reference.LocalName == "headerReference";
                if (existing.Contains(reference.LocalName + ":" + type) || CopySectionStory(sourceMain, targetMain, reference) is not { } id) continue;
                if (targetMain.GetPartById(id)?.RootNamed(W, header ? "hdr" : "ftr") is not { IsNone: false } story) continue;
                TrackStoryAsDeleted(story, options, date);

                OfficeXmlNode added = targetSection.CreateElement(W, reference.LocalName);
                added.SetAttribute(W, "type", type);
                added.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                targetSection.InsertBefore(added, firstReferenceOrSetting);
                existing.Add(reference.LocalName + ":" + type);
            }
        }

        /// <summary>
        /// Keeps the section break of a deleted source paragraph on its deleted copy, as Word's compare does, so the pages
        /// keep the source's sections until the change is accepted. Its headers and footers are copied from the source; a
        /// reference that can't be copied is dropped, and the section then uses the previous section's.
        /// </summary>
        private static void KeepDeletedSectionBreak(WordPackageView targetDocument, OfficeXmlNode properties, OfficeXmlNode sourceParagraph) {
            OfficeXmlNode section = properties.Child(W, "sectPr");
            if (section.IsNone) return;
            section.RemoveChildren(W, "sectPrChange");
            WordPartView? sourceMain = WordPackageView.OwnedPartContaining(sourceParagraph);
            WordPartView? targetMain = targetDocument.Main;
            if (sourceMain == null || targetMain == null || !sourceParagraph.Parent.Is(W, "body")) {
                section.Remove();
                return;
            }

            foreach (OfficeXmlNode reference in section.Children().ToList()) {
                if (reference.NamespaceId != W || reference.LocalName is not ("headerReference" or "footerReference")) continue;
                if (CopySectionStory(sourceMain, targetMain, reference) is { } id) reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                else reference.Remove();
            }
        }

        /// <summary>
        /// Tracks the whole content of a header or footer as deleted: its text and every paragraph mark but the last of the
        /// story or of a table cell, which always stays. Content the source had inserted is part of it; content it had deleted is left out.
        /// </summary>
        private static void TrackStoryAsDeleted(OfficeXmlNode story, WordComparisonOptions options, DateTime date) {
            foreach (OfficeXmlNode element in story.DescendantElements(excludeUnknownContent: false).ToArray()) {
                if (!element.IsInside(story) || element.NamespaceId != W) continue;
                if (element.LocalName is "del" or "moveFrom") {
                    element.Remove();
                } else if (element.LocalName is "ins" or "moveTo" && !element.Parent.Is(W, "rPr")) {
                    element.Tree?.UnwrapElement(element.Node);
                } else if (element.LocalName is "ins" or "moveTo" or "rPrChange" or "pPrChange") {
                    element.Remove();
                }
            }

            List<OfficeXmlNode> paragraphs = story.DescendantElements(excludeUnknownContent: false).Where(element => element.Is(W, "p")).ToList();
            foreach (OfficeXmlNode paragraph in paragraphs) {
                foreach (OfficeXmlNode element in paragraph.DescendantElements(excludeUnknownContent: false).ToArray()) {
                    if (!element.Is(W, "t") && !element.Is(W, "instrText")) continue;
                    OfficeXmlNode deleted = element.Parent.CreateElement(W, element.LocalName == "t" ? "delText" : "delInstrText");
                    deleted.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                    deleted.SetInnerText(element.InnerText);
                    element.InsertAfterSelf(deleted);
                    element.Remove();
                }
                WrapTrackedContent(paragraph, "del", options, date);
            }

            // The last mark of the story or of a table cell stays.
            foreach (OfficeXmlNode paragraph in paragraphs) {
                if (HasFollowingParagraph(paragraph)) TrackParagraphMark(paragraph, "del", options);
            }
        }
    }
}
