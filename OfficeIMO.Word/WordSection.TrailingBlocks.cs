using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    public partial class WordSection {
        // Last paragraph found by TryGetLastBodyBlocks. It is only a starting point: every walk checks
        // that it still belongs to this section, so edits made elsewhere cannot make it wrong.
        private OfficeXmlNode _lastParagraphHint;

        /// <summary>
        /// Finds the last body table or paragraph of this section and its last paragraph. The search
        /// continues forward from the previous answer, because siblings can only be walked forward
        /// cheaply and documents are mostly built by appending.
        /// </summary>
        /// <returns><c>false</c> when the body layout cannot be matched to this section cheaply.</returns>
        internal bool TryGetLastBodyBlocks(out OfficeXmlNode lastBlock, out OfficeXmlNode lastParagraph) {
            lastBlock = default;
            lastParagraph = default;
            if (!TryGetBodyRegion(out OfficeXmlNode body, out OfficeXmlNode regionStart, out OfficeXmlNode regionEnd)) {
                return false;
            }

            OfficeXmlNode hint = _lastParagraphHint;
            bool found = hint.Exists &&
                         hint.Parent == body &&
                         TryFindLastBlocks(hint, regionEnd, out lastBlock, out lastParagraph);
            if (!found && !TryFindLastBlocks(regionStart, regionEnd, out lastBlock, out lastParagraph)) {
                _lastParagraphHint = default;
                return false;
            }

            _lastParagraphHint = lastParagraph;
            return true;
        }

        private static bool TryFindLastBlocks(OfficeXmlNode start, OfficeXmlNode regionEnd, out OfficeXmlNode lastBlock, out OfficeXmlNode lastParagraph) {
            lastBlock = default;
            lastParagraph = default;
            for (OfficeXmlNode current = start; ; current = current.NextSibling) {
                if (current.IsNone) {
                    return regionEnd.IsNone;
                }
                if (current == regionEnd) {
                    return true;
                }

                if (current.Is(SectionNamespace, "p")) {
                    if (IsSectionBoundaryParagraph(current)) {
                        return false;
                    }
                    lastBlock = current;
                    lastParagraph = current;
                } else if (current.Is(SectionNamespace, "tbl")) {
                    lastBlock = current;
                }
            }
        }

        /// <summary>
        /// Collects the body paragraphs that follow <paramref name="lastParagraph"/> and the body tables
        /// that follow <paramref name="lastBlock"/> in this section, in document order. The anchors come
        /// from <see cref="TryGetLastBodyBlocks"/>; a missing anchor collects
        /// from the start of the section.
        /// </summary>
        /// <returns><c>false</c> when an anchor is no longer in this section or the layout cannot be matched.</returns>
        internal bool TryGetBodyBlocksAfter(OfficeXmlNode lastBlock, OfficeXmlNode lastParagraph, List<OfficeXmlNode> paragraphs, List<OfficeXmlNode> tables) {
            paragraphs.Clear();
            tables.Clear();
            if (!TryGetBodyRegion(out OfficeXmlNode body, out OfficeXmlNode regionStart, out OfficeXmlNode regionEnd)) {
                return false;
            }

            OfficeXmlNode current = regionStart;
            if (lastParagraph.Exists) {
                if (lastParagraph.Parent != body) {
                    return false;
                }
                current = lastParagraph;
            }

            bool afterLastBlock = lastBlock.IsNone;
            for (; ; current = current.NextSibling) {
                if (current.IsNone) {
                    if (regionEnd.Exists) {
                        return false;
                    }
                    break;
                }
                if (current == regionEnd) {
                    break;
                }

                if (current.Is(SectionNamespace, "p")) {
                    if (IsSectionBoundaryParagraph(current)) {
                        return false;
                    }
                    if (current != lastParagraph) {
                        paragraphs.Add(current);
                    }
                } else if (current.Is(SectionNamespace, "tbl") && afterLastBlock) {
                    tables.Add(current);
                }

                if (current == lastBlock) {
                    afterLastBlock = true;
                }
            }

            return afterLastBlock;
        }

        /// <summary>
        /// Resolves the first body element of this section and the break paragraph that ends it, or
        /// none for the final section, which runs to the end of the body. A non-final section is
        /// only matched when its break paragraph carries nothing but the section break, because content is
        /// added before that paragraph and every other paragraph of the section precedes it.
        /// </summary>
        private bool TryGetBodyRegion(out OfficeXmlNode body, out OfficeXmlNode regionStart, out OfficeXmlNode regionEnd) {
            body = SdkDocumentBody(_document);
            regionStart = default;
            regionEnd = default;
            List<WordSection> sections = _document.Sections;
            int index = sections.IndexOf(this);
            if (body.IsNone || index < 0) {
                return false;
            }

            if (index < sections.Count - 1) {
                regionEnd = GetBodyBoundaryParagraph(body, SdkSectionNode);
                if (regionEnd.IsNone || !IsPureSectionBreakParagraph(regionEnd)) {
                    return false;
                }
            }

            if (index == 0) {
                regionStart = body.FirstChild;
            } else {
                OfficeXmlNode previousBoundary = GetBodyBoundaryParagraph(body, sections[index - 1].SdkSectionNode);
                if (previousBoundary.IsNone) {
                    return false;
                }
                regionStart = previousBoundary.NextSibling;
            }

            return true;
        }

        private static OfficeXmlNode GetBodyBoundaryParagraph(OfficeXmlNode body, OfficeXmlNode sectionProperties) {
            OfficeXmlNode properties = sectionProperties.Parent;
            OfficeXmlNode paragraph = properties.Parent;
            return properties.Is(SectionNamespace, "pPr") && paragraph.Is(SectionNamespace, "p") && paragraph.Parent == body
                ? paragraph
                : default;
        }
    }
}
