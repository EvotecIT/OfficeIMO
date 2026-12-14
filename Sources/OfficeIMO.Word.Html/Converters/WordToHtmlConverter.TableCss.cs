using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static IEnumerable<WordElement> ExpandTableCellBlockContent(WordTableCell cell) =>
            ExpandTableCellBlockContent(
                cell.Document,
                cell.Node(),
                int.MaxValue,
                CancellationToken.None);

        private static IEnumerable<WordElement> ExpandTableCellBlockContent(
            WordDocument document,
            OfficeXmlNode container,
            long maxElements,
            CancellationToken cancellationToken) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxElements);
            var pending = new Stack<OfficeXmlNode>();
            PushChildrenInDocumentOrder(container, pending);
            long visited = 0;
            while (pending.Count > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (++visited > maxElements) {
                    throw new InvalidDataException(
                        $"The Word table-cell content exceeds the {maxElements}-element HTML conversion limit.");
                }
                OfficeXmlNode child = pending.Pop();
                // A w:p or w:tbl held untyped, inside unknown markup, has no model object; its children are read like a wrapper's.
                if (child.IsW("p") && child.IsModelElement()) {
                    foreach (WordParagraph converted in document.ConvertParagraphNodeToWordParagraphs(child)) {
                        yield return converted;
                    }
                } else if (child.IsW("tbl") && child.IsModelElement()) {
                    yield return WordConverterNodes.CreateTable(document, child);
                } else if (!child.IsW("tcPr")) {
                    // Leaf elements hold no children, so only wrappers (content controls, custom XML,
                    // alternate content) add anything here.
                    PushChildrenInDocumentOrder(child, pending);
                }
            }
        }

        private static void PushChildrenInDocumentOrder(
            OfficeXmlNode container,
            Stack<OfficeXmlNode> pending) {
            for (OfficeXmlNode child = container.LastChild; !child.IsNone; child = child.PreviousSibling) {
                pending.Push(child);
            }
        }

        private static bool IsMarkedListItemTable(WordTable table) {
            OfficeXmlNode content = table.Node().Parent;
            OfficeXmlNode control = content.Parent;
            if (!content.IsW("sdtContent") || control.ContentControlLevel() != WordContentControlLevel.Block) {
                return false;
            }
            return string.Equals(
                control.WChild("sdtPr").ChildVal("tag"),
                HtmlWordRoundTripMarkers.ListItemTableTag,
                StringComparison.Ordinal);
        }

        private static readonly HashSet<string> KnownMonospaceFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "Consolas", "Courier", "Courier New", "Lucida Console", "Lucida Sans Typewriter", "Menlo", "Monaco",
            "SF Mono", "SFMono-Regular", "DejaVu Sans Mono", "Liberation Mono", "Cousine", "Inconsolata",
            "Source Code Pro", "Fira Code", "Fira Mono", "Cascadia Mono", "Cascadia Code", "JetBrains Mono",
            "Roboto Mono", "Ubuntu Mono", "Noto Sans Mono", "Andale Mono", "monospace"
        };

        // A monospace run is code unless monospace is simply the document's own default font.
        private static bool IsInlineCodeRun(WordParagraph run, string? documentFont) =>
            IsMonospaceFontFamily(run.FontFamily)
            && !string.Equals(run.FontFamily, documentFont, StringComparison.OrdinalIgnoreCase);

        /// <summary>Recognises monospace families by name, independent of the fonts installed on this machine.</summary>
        internal static bool IsMonospaceFontFamily(string? family) {
            if (string.IsNullOrWhiteSpace(family)) return false;
            string name = family!.Trim().Trim('"', '\'');
            return KnownMonospaceFonts.Contains(name)
                || name.IndexOf(" Mono", StringComparison.OrdinalIgnoreCase) >= 0
                || name.EndsWith("Mono", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsFollowedByContinuingListParagraph(
            IReadOnlyList<WordElement> elements,
            int tableIndex) {
            int? precedingNumberId = null;
            for (int index = tableIndex - 1; index >= 0; index--) {
                if (elements[index] is WordParagraph paragraph && WordDocumentTraversal.GetListInfo(paragraph) != null) {
                    precedingNumberId = paragraph._listNumberId;
                    break;
                }
            }
            if (!precedingNumberId.HasValue) return false;

            for (int index = tableIndex + 1; index < elements.Count; index++) {
                if (elements[index] is not WordParagraph paragraph || paragraph.IsEmpty) continue;
                return WordDocumentTraversal.GetListInfo(paragraph) != null &&
                       paragraph._listNumberId == precedingNumberId;
            }
            return false;
        }


            string? GetWidthCss(WordTableWidth? width) {
                if (width?.PercentValue is double percent) return $"{FormatCssNumber(percent)}%";
                if (width?.LengthValue is { } length) return $"{FormatCssNumber(length.ToPixels())}px";
                if (width?.Kind == WordTableWidthKind.Auto) return "auto";
                return null;
            }

            // A fixed Word width is a share of the page's text column. Expressing it as a share of
            // the HTML body keeps the table's proportions instead of pinning it to a narrow pixel width.
            // The share is of the text column of the section the table is in, which can be landscape or have
            // other margins than the first section.
            string? GetTopLevelTableWidthCss(WordTable table, WordSection? section) {
                if (table.Width?.LengthValue is not { } length || length <= OfficeLength.Zero) {
                    return GetWidthCss(table.Width);
                }

                section ??= table.Document.Sections.FirstOrDefault();
                double pageWidth = section?.PageSetup.Size.Width?.ToPoints() ?? 612D;
                double textWidth = pageWidth - (section?.PageSetup.Margins.Left?.ToPoints() ?? 72D) - (section?.PageSetup.Margins.Right?.ToPoints() ?? 72D);
                if (textWidth <= 0D) return GetWidthCss(table.Width);
                double percent = Math.Min(100D, length.ToPoints() * 100D / textWidth);
                return $"{FormatCssNumber(percent)}%";
            }

            string? GetTableCellSpacingCss(WordTable table) {
                var cellSpacing = table.StyleDetails?.CellSpacing;
                if (cellSpacing == null || cellSpacing.Value <= global::OfficeIMO.OfficeLength.Zero) {
                    return null;
                }

                return FormatTwips(checked((int)cellSpacing.Value.ToTwips()));
            }

            void AppendColumnGroup(IDocument htmlDoc, IElement tableElement, WordTable table) {
                var columns = GetColumnWidths(table);
                if (columns.Count == 0) {
                    return;
                }

                var colGroup = CreateOutputElement(htmlDoc, "colgroup");
                foreach (var width in columns) {
                    var col = CreateOutputElement(htmlDoc, "col");
                    var widthCss = GetWidthCss(width);
                    if (!string.IsNullOrEmpty(widthCss)) {
                        SetOutputAttribute(col, "style", $"width:{widthCss}", "TableColumn:style");
                    }
                    colGroup.AppendChild(col);
                }
                tableElement.AppendChild(colGroup);
            }

            List<WordTableWidth?> GetColumnWidths(WordTable table) {
                if (table.Rows.Count == 0) {
                    return new List<WordTableWidth?>();
                }

                var gridColumns = GetGridColumnWidths(table);
                var firstRow = table.Rows[0];
                // The first row's cell widths are column widths only when each of its cells takes
                // one grid column and every grid column has one of its cells.
                OfficeXmlNode firstRowNode = firstRow.RowNode;
                if (WordTableXml.GridBefore(firstRowNode) > 0 || WordTableXml.GridAfter(firstRowNode) > 0) {
                    return gridColumns;
                }
                var columns = new List<WordTableWidth?>();
                foreach (var cell in firstRow.Cells) {
                    if (cell.HorizontalMerge == WordCellMerge.Continue || cell.VerticalMerge == WordCellMerge.Continue) {
                        return gridColumns;
                    }
                    if (cell.ColumnSpan > 1) {
                        return gridColumns;
                    }
                    if (cell.HorizontalMerge == WordCellMerge.Restart || cell.VerticalMerge == WordCellMerge.Restart) {
                        return gridColumns;
                    }
                    if (cell.Width == null || GetWidthCss(cell.Width) == null) {
                        return gridColumns;
                    }

                    columns.Add(cell.Width);
                }

                if (columns.Count > 0 && (gridColumns.Count == 0 || columns.Count == gridColumns.Count)) {
                    return columns;
                }

                return gridColumns;
            }

            // A browser sizes a column from the cells that take that column alone. A column that only
            // sits inside wider cells, or where a row skips columns, gets a share of those cells that
            // the browser guesses, so rows whose cells end at different columns stop lining up. The
            // table's grid then sets each column's width, when it has a usable width for every column.
            static bool ColumnsNeedTableGrid(WordTable table) {
                OfficeXmlNode tableNode = table.TableNode;
                int gridColumnCount = 0;
                foreach (OfficeXmlNode gridColumn in tableNode.WChild("tblGrid").WElements("gridCol")) {
                    if (gridColumn.WInt32("w") is not > 0) {
                        return false;
                    }
                    gridColumnCount++;
                }
                if (gridColumnCount == 0) {
                    return false;
                }

                var columnHasOwnCell = new bool[gridColumnCount];
                foreach (OfficeXmlNode row in WordTableXml.Rows(tableNode)) {
                    long column = WordTableXml.GridBefore(row);
                    foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                        int span = WordTableXml.GridSpan(cell);
                        if (span == 1 &&
                            cell.WChild("tcPr").WChild("hMerge").IsNone &&
                            column >= 0 &&
                            column < gridColumnCount) {
                            columnHasOwnCell[column] = true;
                        }
                        column += span;
                    }
                    if (column + WordTableXml.GridAfter(row) > gridColumnCount) {
                        // The grid doesn't describe this row's columns.
                        return false;
                    }
                }

                return Array.IndexOf(columnHasOwnCell, false) >= 0;
            }

            List<WordTableWidth?> GetGridColumnWidths(WordTable table) {
                var gridWidths = table.GridColumnWidth;
                return gridWidths.Count > 0
                    ? gridWidths.Select(width => (WordTableWidth?)WordTableWidth.Length(width)).ToList()
                    : new List<WordTableWidth?>();
            }

            // A cell whose text Word turns on its side: top to bottom, or bottom to top as in a rotated header.
            static string? GetCellWritingMode(WordTextDirection? direction) => direction switch {
                WordTextDirection.TopToBottomRightToLeft or WordTextDirection.TopToBottomRightToLeft2010 or
                    WordTextDirection.TopToBottomRightToLeftRotated or WordTextDirection.TopToBottomRightToLeftRotated2010 => "vertical-rl",
                WordTextDirection.TopToBottomLeftToRightRotated or WordTextDirection.TopToBottomLeftToRightRotated2010 => "vertical-lr",
                WordTextDirection.BottomToTopLeftToRight or WordTextDirection.BottomToTopLeftToRight2010 => "sideways-lr",
                _ => null,
            };

            static string FormatCssNumber(double value) {
                return OfficeRounding.Round(value, 2).ToString("0.##", CultureInfo.InvariantCulture);
            }

            string? GetTextAlignCss(WordParagraphAlignment? justification) {
                if (justification == null) {
                    return null;
                }

                if (justification == WordParagraphAlignment.Center) {
                    return "center";
                }

                if (justification == WordParagraphAlignment.Right) {
                    return "right";
                }

                if (justification == WordParagraphAlignment.Left) {
                    return "left";
                }

                if (justification == WordParagraphAlignment.Both) {
                    return "justify";
                }

                return null;
            }

            WordParagraphAlignment? GetCellAlignment(WordTableCell cell) {
                WordParagraphAlignment? align = null;
                foreach (var p in cell.Paragraphs) {
                    if (p.Alignment == null) {
                        continue;
                    }
                    if (align == null) {
                        align = p.Alignment;
                    } else if (align != p.Alignment) {
                        return null;
                    }
                }
                return align;
            }

            string? BuildBorderCss(string? style, string? colorHex, uint? size) {
                if (style == null) {
                    return null;
                }

                if (style == "nil") {
                    // Word nil wins a collapsed-border conflict against a visible neighbour.
                    return "hidden";
                }
                if (style == "none") {
                    // Word none yields to the opposing border in a collapsed conflict.
                    return "none";
                }

                string cssStyle = WordBorderCss.ToCssStyle(style);
                string? normalizedColor = NormalizeSixDigitHexColor(colorHex);
                string color = normalizedColor != null ? $"#{normalizedColor}" : "black";
                double linePoints = size != null ? size.Value / 8.0 : 1.0;
                // A compound border's CSS width spans all of its lines and gaps.
                string width = WordBorderCss.FormatPoints(WordBorderCss.ToCssWidthPoints(style, linePoints));
                return $"{width} {cssStyle} {color}";
            }

            List<string> GetBorderCss(WordTableCell cell) {
                List<string> styles = new();
                string? ReadBorder(WordTableBorderSide side) {
                    OfficeXmlNode border = WordConverterNodes.ResolveTableCellBorderNode(cell, side);
                    return BuildBorderCss(border.WVal(), WordConverterNodes.ResolveBorderColorHex(border, cell.Document), border.WUInt32("sz"));
                }
                var left = ReadBorder(WordTableBorderSide.Left);
                var right = ReadBorder(WordTableBorderSide.Right);
                var top = ReadBorder(WordTableBorderSide.Top);
                var bottom = ReadBorder(WordTableBorderSide.Bottom);

                if (left == null && right == null && top == null && bottom == null) {
                    return styles;
                }

                if (left == top && top == right && right == bottom && left != null) {
                    styles.Add($"border:{left}");
                } else {
                    if (left != null) {
                        styles.Add($"border-left:{left}");
                    }
                    if (right != null) {
                        styles.Add($"border-right:{right}");
                    }
                    if (top != null) {
                        styles.Add($"border-top:{top}");
                    }
                    if (bottom != null) {
                        styles.Add($"border-bottom:{bottom}");
                    }
                }

                return styles;
            }

            string? GetParagraphBottomRuleCss(WordParagraph paragraph) {
                var borders = paragraph.Borders;
                string? rule = BuildBorderCss(borders.BottomStyle?.ToOpenXmlToken(), borders.BottomColorValue, WordBorderLengths.ToSize(borders.BottomSize));
                return rule is "none" or "hidden" ? null : rule;
            }

            List<string> GetParagraphBorderCss(WordParagraph p) {
                List<string> styles = new();
                var b = p.Borders;
                if (b == null) return styles;

                // Preserve native eighth-point quantization in the CSS point width.
                var left = BuildBorderCss(b.LeftStyle?.ToOpenXmlToken(), b.LeftColorValue, WordBorderLengths.ToSize(b.LeftSize));
                var right = BuildBorderCss(b.RightStyle?.ToOpenXmlToken(), b.RightColorValue, WordBorderLengths.ToSize(b.RightSize));
                var top = BuildBorderCss(b.TopStyle?.ToOpenXmlToken(), b.TopColorValue, WordBorderLengths.ToSize(b.TopSize));
                var bottom = BuildBorderCss(b.BottomStyle?.ToOpenXmlToken(), b.BottomColorValue, WordBorderLengths.ToSize(b.BottomSize));

                if (left == null && right == null && top == null && bottom == null) {
                    return styles;
                }
                if (left == top && top == right && right == bottom && left != null) {
                    styles.Add($"border:{left}");
                } else {
                    if (left != null) styles.Add($"border-left:{left}");
                    if (right != null) styles.Add($"border-right:{right}");
                    if (top != null) styles.Add($"border-top:{top}");
                    if (bottom != null) styles.Add($"border-bottom:{bottom}");
                }
                return styles;
            }

            // The w:between border Word draws above each later paragraph of a border group, with its space.
            List<string> GetParagraphBetweenBorderCss(WordParagraph paragraph) {
                List<string> styles = new();
                var edge = paragraph.Borders.Edge("between");
                string? between = BuildBorderCss(edge.WVal(), edge.WAttr("color"), edge.WUInt32("sz"));
                if (between == null || between == "none" || between == "hidden") {
                    return styles;
                }
                styles.Add($"border-top:{between}");
                if (edge.WUInt32("space") is uint space && space > 0) {
                    styles.Add($"padding-top:{WordBorderCss.FormatPoints(space)}");
                }
                return styles;
            }

            // The padding a paragraph's w:space puts between each border and the text, and how far
            // each side border sits outside the text: its space plus its whole CSS width.
            (List<string> Padding, int LeftOutsetTwips, int RightOutsetTwips) GetParagraphBorderBox(WordParagraph paragraph) {
                var borders = paragraph.Borders;
                List<string> padding = new();
                int leftOutset = Side("left", borders.LeftStyle, borders.LeftSize, borders.LeftSpace);
                int rightOutset = Side("right", borders.RightStyle, borders.RightSize, borders.RightSpace);
                Side("top", borders.TopStyle, borders.TopSize, borders.TopSpace);
                Side("bottom", borders.BottomStyle, borders.BottomSize, borders.BottomSpace);
                return (padding, leftOutset, rightOutset);

                int Side(string side, WordBorderStyle? style, OfficeLength? size, OfficeLength? space) {
                    string? token = style?.ToOpenXmlToken();
                    if (token == null || token == "none" || token == "nil") {
                        return 0;
                    }
                    double spacePoints = space?.ToPoints() ?? 0;
                    if (spacePoints > 0) {
                        padding.Add($"padding-{side}:{WordBorderCss.FormatPoints(spacePoints)}");
                    }
                    double linePoints = WordBorderLengths.ToSize(size) is uint eighths ? eighths / 8D : 1D;
                    double widthPoints = WordBorderCss.ToCssWidthPoints(token, linePoints);
                    return (int)Math.Round((spacePoints + widthPoints) * 20);
                }
            }

    }
}
