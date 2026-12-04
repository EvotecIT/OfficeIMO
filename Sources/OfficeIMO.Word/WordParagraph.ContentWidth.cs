using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>
        /// Estimates the authored content width available to an inline drawing in this paragraph as a physical length.
        /// </summary>
        /// <returns>A positive width after the containing cell or section geometry and direct paragraph indents.</returns>
        /// <remarks>
        /// Uses the containing table cell's existing width estimate, or the owning section's page margins and
        /// column settings. Unequal flowing columns use their smallest authored width because Word's final
        /// pagination determines which column contains the paragraph. Header/footer stories use the full page
        /// content width and must have a unique width across their owning sections. This is an authored geometry
        /// estimate, not Word's measured automatic table layout, pagination, or remaining space on a text line.
        /// Explicit drawing dimensions can be used where the authored geometry is insufficient.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// The paragraph is detached, belongs to an unsupported text box, has ambiguous story geometry,
        /// or its margins and indents leave no positive content width.
        /// </exception>
        public OfficeLength GetContentWidth() {
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.Parent.IsNone) {
                throw new InvalidOperationException("The paragraph must be attached to a document before its content width can be estimated.");
            }
            if (!paragraph.Ancestor(W, "txbxContent").IsNone) {
                throw new InvalidOperationException("Text-box content width requires explicit drawing dimensions.");
            }

            WordPackageView package = WordPackageView.For(_document);
            OfficeXmlNode settings = package.Main?.FirstPart(WordPackageView.SettingsRelationshipType)?.Root ?? default;
            bool gutterAtTop = settings.WChild("gutterAtTop").OnOff() == true;
            bool header = !paragraph.Ancestor(W, "hdr").IsNone;
            bool footer = !paragraph.Ancestor(W, "ftr").IsNone;
            double containerWidth, tablePageWidth;
            if (header || footer) {
                WordPartView? story = WordPackageView.PartContaining(_document, paragraph);
                var owners = GetRunningStoryOwners(package.Main, story, header);
                if (owners.Count == 0) {
                    throw new InvalidOperationException("The header/footer paragraph has no owning section geometry. Use explicit drawing dimensions.");
                }
                containerWidth = GetSectionPageContentWidthPoints(owners[0], gutterAtTop);
                if (owners.Any(section => GetSectionPageContentWidthPoints(section, gutterAtTop) != containerWidth)) {
                    throw new InvalidOperationException("The shared header/footer belongs to sections with different content widths. Use explicit drawing dimensions.");
                }
                tablePageWidth = GetSectionPageContentWidthPoints(owners[0], gutterAtTop: true);
            } else {
                WordSection? section = GetBodySection();
                if (section == null) {
                    throw new InvalidOperationException("The paragraph has no supported owning section geometry. Use explicit drawing dimensions.");
                }
                containerWidth = GetSectionColumnContentWidthPoints(section, gutterAtTop);
                tablePageWidth = GetSectionPageContentWidthPoints(section, gutterAtTop: true);
            }

            OfficeXmlNode cell = paragraph.Ancestor(W, "tc");
            if (!cell.IsNone) {
                int twips = EstimateInlineCellWidth(cell, checked((int)(tablePageWidth * 20D)));
                if (twips <= 0) {
                    throw new InvalidOperationException("The containing cell has no usable width estimate. Use explicit drawing dimensions.");
                }
                containerWidth = Math.Min(containerWidth, twips / 20D);
            }

            double before = Math.Max(0D, IndentationBefore?.ToPoints() ?? 0D);
            double after = Math.Max(0D, IndentationAfter?.ToPoints() ?? 0D);
            double firstLine = IndentationHanging?.ToPoints() > 0D ? 0D : Math.Max(0D, IndentationFirstLine?.ToPoints() ?? 0D);
            double width = containerWidth - before - after - firstLine;
            if (width <= 0D) {
                throw new InvalidOperationException("The paragraph margins and indents leave no positive content width. Use explicit drawing dimensions.");
            }
            return OfficeLength.Points(width);
        }

        private static double GetSectionPageContentWidthPoints(WordSection section, bool gutterAtTop) {
            double gutter = gutterAtTop ? 0D : checked((uint)(section.PageSetup.Margins.Gutter.GetValueOrDefault().ToTwips()));
            return ((checked((uint?)(section.PageSetup.Size.Width?.ToTwips())) ?? checked((uint)(WordPageSizes.A4.Width.ToTwips())))
                - (double)checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())) - checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())) - gutter) / 20D;
        }

        private static double GetSectionColumnContentWidthPoints(WordSection section, bool gutterAtTop) {
            double width = GetSectionPageContentWidthPoints(section, gutterAtTop);
            IReadOnlyList<WordSectionColumn> definitions = section.ColumnDefinitions;
            if (definitions.Count > 0) {
                return Math.Min(width, definitions.Min(column => column.Width.ToPoints()));
            }
            int count = Math.Max(1, section.ColumnCount ?? 1);
            double gap = Math.Max(0D, section.ColumnsSpace?.ToPoints() ?? 36D);
            return (width - gap * (count - 1)) / count;
        }

        private List<WordSection> GetRunningStoryOwners(WordPartView? main, WordPartView? story, bool header) {
            var owners = new List<WordSection>();
            if (main == null || story == null) return owners;
            string type = header ? WordPackageView.HeaderRelationshipType : WordPackageView.FooterRelationshipType;
            var ids = new HashSet<string>(main.Relationships.Where(relationship => relationship.Type == type &&
                string.Equals(relationship.Target, story.PartName, StringComparison.OrdinalIgnoreCase))
                .Select(relationship => relationship.Id), StringComparer.Ordinal);
            if (ids.Count == 0) return owners;
            var inheritedTypes = new HashSet<string>(StringComparer.Ordinal);
            foreach (WordSection section in _document.Sections) {
                foreach (OfficeXmlNode reference in section.SectionNode.WElements(header ? "headerReference" : "footerReference")) {
                    string kind = reference.WAttr("type") ?? "default";
                    if (reference.Attribute(WordXml.R, "id") is { } id && ids.Contains(id)) inheritedTypes.Add(kind);
                    else inheritedTypes.Remove(kind);
                }
                if (inheritedTypes.Count != 0) owners.Add(section);
            }
            return owners;
        }

        private static int EstimateInlineCellWidth(OfficeXmlNode cell, int pageWidth, int depth = 0) {
            if (depth >= 128) throw new InvalidDataException("Word nested table geometry exceeds the supported depth.");
            OfficeXmlNode row = cell.Parent;
            OfficeXmlNode table = row.Parent;
            if (!row.Is(W, "tr") || !table.Is(W, "tbl")) return 0;
            OfficeXmlNode[] cells = WordInlineCollections.TableCells(table, includeNestedTables: false)
                .Where(candidate => candidate.Ancestor(W, "tr") == row).ToArray();
            int index = Array.IndexOf(cells, cell);
            if (index < 0) return 0;
            int gridIndex = row.WChild("trPr").WChild("gridBefore").WInt32("val") ?? 0;
            for (int previous = 0; previous < index; previous++) gridIndex = checked(gridIndex + GridSpan(cells[previous]));
            int span = GridSpan(cell);
            OfficeXmlNode properties = cell.WChild("tcPr");
            if (span == 1 && properties.WChild("hMerge").WVal() == "restart") {
                for (int continuation = index + 1; continuation < cells.Length; continuation++) {
                    OfficeXmlNode merge = cells[continuation].WChild("tcPr").WChild("hMerge");
                    if (merge.IsNone || merge.WVal() == "restart") break;
                    span = checked(span + GridSpan(cells[continuation]));
                }
            }
            OfficeXmlNode tableProperties = table.WChild("tblPr");
            int total = table.WChild("tblGrid").WElements("gridCol").Skip(Math.Max(0, gridIndex)).Take(span)
                .Sum(column => column.WInt32("w") ?? 0);
            if (total <= 0) {
                OfficeXmlNode host = table.Ancestor(W, "tc");
                int available = host.IsNone ? (pageWidth > 0 ? pageWidth : 9000) : EstimateInlineCellWidth(host, pageWidth, depth + 1);
                OfficeXmlNode width = tableProperties.WChild("tblW");
                string? type = width.WAttr("type");
                string? value = width.WAttr("w");
                if (type is null or "dxa" && width.WInt32("w") is int twips && twips > 0)
                    return host.IsNone ? twips : Math.Min(available, twips);
                if (type == "pct" && MaximumPercentage(value) is double fraction && fraction > 0D) {
                    int desired = (int)Math.Round(available * fraction);
                    return host.IsNone ? desired : Math.Min(available, desired);
                }
                return available;
            }

            OfficeXmlNode margins = properties.WChild("tcMar");
            OfficeXmlNode defaults = tableProperties.WChild("tblCellMar");
            OfficeXmlNode borders = properties.WChild("tcBorders");
            return Math.Max(1, total - Margin("left") - Margin("right") - Border("left") - Border("right"));

            int Margin(string side) {
                int value = margins.WChild(side).WInt32("w") ?? 0;
                if (value == 0) value = defaults.WChild(side).WInt32("w") ?? 0;
                return value == 0 ? 108 : value;
            }

            int Border(string side) => borders.WChild(side).WInt32("sz") is int unit && unit > 0
                ? (int)Math.Ceiling(unit * 2.5D) : 10;
        }

        private static int GridSpan(OfficeXmlNode cell) => Math.Max(1, cell.WChild("tcPr").WChild("gridSpan").WInt32("val") ?? 1);

        private static double? MaximumPercentage(string? value) {
            if (string.IsNullOrEmpty(value)) return null;
            bool percentSign = value!.EndsWith("%", StringComparison.Ordinal);
            string number = percentSign ? value.Substring(0, value.Length - 1) : value;
            return double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double total)
                ? total / (percentSign ? 100D : 5000D) : null;
        }
    }
}
