using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static void AnalyzeBlockOrder(WordPackageView source, WordPackageView target, WordComparisonResult result, WordComparisonOptions options) {
            List<OrderedBlock> sourceBlocks = GetOrderedBlocks(source);
            List<OrderedBlock> targetBlocks = GetOrderedBlocks(target);
            if (sourceBlocks.Count < 2 || sourceBlocks.Count != targetBlocks.Count) {
                return;
            }

            // Keys hold the blocks' whole text, so they are read one by one and only one side's are kept.
            IEnumerable<string> Keys(List<OrderedBlock> blocks) {
                var reader = new BlockKeyReader(options);
                return blocks.Select(reader.MatchKey);
            }
            if (Keys(sourceBlocks).SequenceEqual(Keys(targetBlocks), StringComparer.Ordinal) ||
                !HaveSameMultiset(Keys(sourceBlocks), Keys(targetBlocks))) {
                return;
            }

            result.Add(new WordComparisonFinding(
                WordComparisonScope.Paragraph,
                WordComparisonChangeKind.Modified,
                "document-order",
                null,
                null,
                string.Join(" -> ", sourceBlocks.Select(DisplayText).ToArray()),
                string.Join(" -> ", targetBlocks.Select(DisplayText).ToArray()),
                "Document block order changed."),
                targetBlocks[0].DocumentOrder);
        }

        private static List<OrderedBlock> GetOrderedBlocks(WordPackageView document) {
            var blocks = new List<OrderedBlock>();
            WordPartView? mainPart = document.Main;
            AddOrderedBlocks(blocks, mainPart, BodyOf(mainPart), BodyPartKey, BodyPartOrderBase);

            if (mainPart != null) {
                int headerIndex = 0;
                foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                    AddOrderedBlocks(blocks, headerPartKey.Key, HeaderRoot(headerPartKey.Key), headerPartKey.Value, HeaderPartOrderBase + (headerIndex * RelatedPartOrderStride));
                    headerIndex++;
                }

                int footerIndex = 0;
                foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                    AddOrderedBlocks(blocks, footerPartKey.Key, FooterRoot(footerPartKey.Key), footerPartKey.Value, FooterPartOrderBase + (footerIndex * RelatedPartOrderStride));
                    footerIndex++;
                }

                List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
                for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                    string noteId = footnoteIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    AddOrderedBlocks(blocks, FootnotesPart(mainPart), footnotes[footnoteIndex], FootnotePartKeyPrefix + noteId, FootnotePartOrderBase + (footnoteIndex * RelatedPartOrderStride));
                }

                List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
                for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                    string noteId = endnoteIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    AddOrderedBlocks(blocks, EndnotesPart(mainPart), endnotes[endnoteIndex], EndnotePartKeyPrefix + noteId, EndnotePartOrderBase + (endnoteIndex * RelatedPartOrderStride));
                }
            }

            return blocks;
        }

        private static void AddOrderedBlocks(List<OrderedBlock> blocks, WordPartView? part, OfficeXmlNode container, string partKey, int orderBase) {
            foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(container, orderBase)) {
                OfficeXmlNode element = ordered.Element;
                if (element.NamespaceId != W) {
                    continue;
                }

                switch (element.LocalName) {
                    case "p" when !HasAncestorW(element, "tc") && !HoldsOnlyImages(element):
                    case "tbl" when !HasAncestorW(element, "tc"):
                        blocks.Add(new OrderedBlock(element, default, part, partKey, ordered.DocumentOrder));
                        break;
                    case "tc":
                        int blockIndex = 0;
                        for (OfficeXmlNode child = element.FirstChild; !child.IsNone; child = child.NextSibling) {
                            if (child.Is(W, "tbl") || child.Is(W, "p") && !HoldsOnlyImages(child)) {
                                blocks.Add(new OrderedBlock(child, element, part, partKey, ordered.DocumentOrder + blockIndex));
                            }

                            blockIndex++;
                        }

                        break;
                }
            }
        }

        private static bool HoldsOnlyImages(OfficeXmlNode paragraph) => HasImageContent(paragraph) && GetParagraphText(paragraph).Length == 0;

        private static string DisplayText(OrderedBlock block) =>
            (block.Cell.Exists ? "cell-" : string.Empty) +
            (block.Element.Is(W, "p") ? "paragraph:" + GetParagraphText(block.Element) : "table:" + GetTableText(block.Element));

        /// <summary>Reads what identifies each block when asked for the blocks in document order.</summary>
        private sealed class BlockKeyReader {
            private readonly WordComparisonOptions _options;
            private readonly SiblingOrdinals _ordinals = new();
            private OfficeXmlNode _cell;
            private string _cellKey = string.Empty;

            internal BlockKeyReader(WordComparisonOptions options) => _options = options;

            internal string MatchKey(OrderedBlock block) {
                bool paragraph = block.Element.Is(W, "p");
                string content = paragraph ? GetParagraphMatchText(block.Element, block.Part, _options) : GetTableMatchKey(block.PartKey, block.Element, block.Part, _options);
                if (block.Cell.IsNone) return paragraph ? "paragraph:" + block.PartKey + ":" + content : "table:" + content;
                if (block.Cell != _cell) {
                    _cell = block.Cell;
                    _cellKey = block.PartKey + ":cell:" + GetStableElementPath(_cell, _ordinals) + ":";
                }

                return (paragraph ? "cell-paragraph:" : "cell-table:") + _cellKey + content;
            }
        }

        private static bool HaveSameMultiset(IEnumerable<string> source, IEnumerable<string> target) {
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string key in source) {
                counts.TryGetValue(key, out int count);
                counts[key] = count + 1;
            }

            foreach (string key in target) {
                if (!counts.TryGetValue(key, out int count)) {
                    return false;
                }

                if (count == 1) {
                    counts.Remove(key);
                } else {
                    counts[key] = count - 1;
                }
            }

            return counts.Count == 0;
        }

        /// <summary>A paragraph or table and its place, with the table cell that holds it when it is in one.</summary>
        private readonly struct OrderedBlock {
            internal OrderedBlock(OfficeXmlNode element, OfficeXmlNode cell, WordPartView? part, string partKey, int documentOrder) {
                Element = element;
                Cell = cell;
                Part = part;
                PartKey = partKey;
                DocumentOrder = documentOrder;
            }

            internal OfficeXmlNode Element { get; }

            internal OfficeXmlNode Cell { get; }

            internal WordPartView? Part { get; }

            internal string PartKey { get; }

            internal int DocumentOrder { get; }
        }
    }
}
