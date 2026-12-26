using System.Globalization;
using OfficeIMO.Word;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    private static void CopyWordElements(IReadOnlyList<WordElement> elements, RtfDocument destination, Dictionary<string, int> revisionAuthorIndexes) {
        var seenParagraphs = new HashSet<OfficeXmlNode>();
        foreach (WordElement element in WordDocumentTraversal.ExpandBlockContentControls(elements, CancellationToken.None, includeGalleries: true)) {
            if (element is WordParagraph wordParagraph) {
                if (!seenParagraphs.Add(wordParagraph.Node())) {
                    continue;
                }

                if (TryCopyImageBlock(wordParagraph, destination)) {
                    continue;
                }

                RtfParagraph paragraph = destination.AddParagraph();
                CopyParagraphFormatting(wordParagraph, paragraph, destination);
                AppendFormattedRuns(wordParagraph, paragraph, destination, revisionAuthorIndexes);
            } else if (element is WordTable table) {
                CopyTable(table, destination.AddTable(0, GetColumnCount(table)), destination, revisionAuthorIndexes, 1);
            }
        }
    }

    private static void CopyWordElements(IReadOnlyList<WordElement> elements, RtfSection destination, RtfDocument document, Dictionary<string, int> revisionAuthorIndexes) {
        var seenParagraphs = new HashSet<OfficeXmlNode>();
        foreach (WordElement element in WordDocumentTraversal.ExpandBlockContentControls(elements, CancellationToken.None, includeGalleries: true)) {
            if (element is WordParagraph wordParagraph) {
                if (!seenParagraphs.Add(wordParagraph.Node())) {
                    continue;
                }

                if (TryCopyImageBlock(wordParagraph, destination)) {
                    continue;
                }

                RtfParagraph paragraph = destination.AddParagraph();
                CopyParagraphFormatting(wordParagraph, paragraph, document);
                AppendFormattedRuns(wordParagraph, paragraph, document, revisionAuthorIndexes);
            } else if (element is WordTable table) {
                CopyTable(table, destination.AddTable(0, GetColumnCount(table)), document, revisionAuthorIndexes, 1);
            }
        }
    }

    private static void CopyTable(WordTable source, RtfTable destination, RtfDocument document, Dictionary<string, int> revisionAuthorIndexes, int tableDepth) {
        RtfTableTraversalGuard.EnsureDepth(tableDepth);
        int? cellGap = GetWordTableCellGap(source);
        int? tableLeftIndent = GetWordTableLeftIndent(source);
        if (cellGap.HasValue) {
            tableLeftIndent = (tableLeftIndent ?? 0) - GetWordTableGapIndentAdjustment(source, cellGap.Value);
        }
        int? tableLeftPadding = cellGap.HasValue ? null : GetWordTableLeftPadding(source);
        int? tableRightPadding = cellGap.HasValue ? null : GetWordTableRightPadding(source);
        OfficeHorizontalAlignment? tableAlignment = ToRtfTableAlignment(source.Alignment);
        OfficeXmlNode tableWidthNode = source.PropertiesNode().ModelChild("tblW");
        RtfTableWidthUnit? tableWidthUnit = ToRtfTableWidthUnit(tableWidthNode);
        int? tableWidth = ToRtfPreferredWidthValue(tableWidthNode);
        int[] grid = source.Node().ModelChild("tblGrid").ModelChildren("gridCol").Select(column => Math.Max(0, WordXml.ParseInt32(column.WAttr("w")) ?? 0)).ToArray();
        foreach (WordTableRow wordRow in source.Rows) {
            RtfTableRow row = destination.AddRow();
            row.RepeatHeader = wordRow.RepeatHeaderRow;
            row.KeepTogether = !wordRow.AllowRowBreakAcrossPages;
            row.HeightTwips = checked((int?)(wordRow.Height?.ToTwips()));
            row.CellGapTwips = cellGap;
            row.PaddingLeftTwips = tableLeftPadding;
            row.PaddingRightTwips = tableRightPadding;
            row.Alignment = tableAlignment;
            row.PreferredWidthUnit = tableWidthUnit;
            row.PreferredWidthValue = tableWidth;
            int gridColumn = WordTableXml.GridBefore(wordRow.Node());
            // RTF measures cell edges from the same origin as the row's left edge.
            int skipped = grid.Take(gridColumn).Sum();
            int rightBoundary = (tableLeftIndent ?? 0) + skipped;
            row.LeftIndentTwips = skipped > 0 ? rightBoundary : tableLeftIndent;
            foreach (WordTableCell wordCell in wordRow.GetCells(readOnly: true)) {
                int span = WordTableXml.GridSpan(wordCell.Node());
                int width = wordCell.Width?.LengthValue is { } physicalWidth
                    ? Math.Max(1, checked((int)physicalWidth.ToTwips()))
                    : gridColumn + span <= grid.Length && grid.Skip(gridColumn).Take(span).Sum() is > 0 and var gridWidth ? gridWidth : 2400 * span;
                gridColumn += span;
                rightBoundary += width;
                RtfTableCell cell = row.AddCell(RtfNativeUnits.FromTwips(rightBoundary));
                CopyCellProperties(wordCell, cell, document);
                // A table style can give a region such as the first row other margins than the rest of the table.
                cell.PaddingLeftTwips ??= GetDifferingPadding(wordCell, "left", cellGap ?? tableLeftPadding);
                cell.PaddingRightTwips ??= GetDifferingPadding(wordCell, "right", cellGap ?? tableRightPadding);
                CopyCellParagraphs(wordCell, cell, document, revisionAuthorIndexes, tableDepth);
            }
        }

        int? GetDifferingPadding(WordTableCell cell, string side, int? tablePadding) =>
            tablePadding.HasValue && WordRunFormatting.ResolveTableCellMarginTwips(cell, source, side) is var padding && padding != tablePadding ? padding : null;
    }

    private static void CopyCellProperties(WordTableCell source, RtfTableCell destination, RtfDocument document) {
        destination.HorizontalMerge = ToRtfCellMerge(source.HorizontalMerge);
        destination.VerticalMerge = ToRtfCellMerge(source.VerticalMerge);
        destination.VerticalAlignment = ToRtfCellVerticalAlignment(source.VerticalAlignment);
        destination.TextFlow = ToRtfCellTextFlow(source.TextDirection);
        OfficeXmlNode cellProperties = source.PropertiesNode();
        destination.PreferredWidthUnit = ToRtfTableWidthUnit(cellProperties.ModelChild("tcW"));
        destination.PreferredWidthValue = ToRtfPreferredWidthValue(cellProperties.ModelChild("tcW"));
        destination.NoWrap = !source.WrapText;
        destination.FitText = source.FitText;

        // The cell's own shading and borders, or those its table and table style give a cell in this place.
        OfficeXmlNode shadingNode = WordRunFormatting.ResolveTableCellShading(source);
        string? shading = WordRunFormatting.ResolveShadingBackgroundColorHex(shadingNode, source.Document) ?? source.ShadingFillValue;
        if (!string.IsNullOrWhiteSpace(shading) && TryParseHexColor(shading!, out byte red, out byte green, out byte blue)) {
            destination.BackgroundColorIndex = GetOrAddColor(document, red, green, blue);
        }

        string? foreground = WordConverterNodes.ResolveShadingForegroundColorHex(shadingNode, source.Document);
        if (!string.IsNullOrWhiteSpace(foreground) &&
            !string.Equals(foreground, "auto", StringComparison.OrdinalIgnoreCase) &&
            TryParseHexColor(foreground!, out red, out green, out blue)) {
            destination.ShadingForegroundColorIndex = GetOrAddColor(document, red, green, blue);
        }

        CopyCellShadingPattern(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(shadingNode.WVal(), out WordShadingPattern pattern) ? pattern : null, destination);
        CopyCellPadding(source, destination);
        CopyCellBorders(source, destination, document);
    }

    private static void CopyCellShadingPattern(WordShadingPattern? source, RtfTableCell destination) {
        if (!source.HasValue) {
            return;
        }

        int? shading = ToRtfShadingPercent(source.Value);
        if (shading.HasValue) {
            destination.ShadingPatternPercent = shading;
        }

        destination.ShadingPattern = ToRtfShadingPattern(source.Value);
    }

    private static void CopyCellPadding(WordTableCell source, RtfTableCell destination) {
        destination.PaddingTopTwips = checked((short?)(source.PaddingTop?.ToTwips()));
        destination.PaddingLeftTwips = checked((short?)(source.PaddingLeft?.ToTwips()));
        destination.PaddingBottomTwips = checked((short?)(source.PaddingBottom?.ToTwips()));
        destination.PaddingRightTwips = checked((short?)(source.PaddingRight?.ToTwips()));
    }

    private static void CopyCellBorders(WordTableCell source, RtfTableCell destination, RtfDocument document) {
        CopyCellBorder(WordRunFormatting.ResolveTableCellBorder(source, WordTableBorderSide.Top), destination.TopBorder);
        CopyCellBorder(WordRunFormatting.ResolveTableCellBorder(source, WordTableBorderSide.Left), destination.LeftBorder);
        CopyCellBorder(WordRunFormatting.ResolveTableCellBorder(source, WordTableBorderSide.Bottom), destination.BottomBorder);
        CopyCellBorder(WordRunFormatting.ResolveTableCellBorder(source, WordTableBorderSide.Right), destination.RightBorder);
        CopyCellBorder(WordRunFormatting.ResolveTableCellDiagonalBorder(source, descending: true), destination.TopLeftToBottomRightBorder);
        CopyCellBorder(WordRunFormatting.ResolveTableCellDiagonalBorder(source, descending: false), destination.TopRightToBottomLeftBorder);

        void CopyCellBorder(OfficeXmlNode border, RtfTableCellBorder target) {
            target.Style = ToRtfBorderStyle(border.WVal());
            target.WidthTwips = ReadBorderWidth(border);
            target.ColorIndex = ReadBorderColor(border, source.Document, document);
        }
    }

    // RTF states border widths in twips and Word in eighths of a point.
    private static int ToRtfBorderWidth(uint wordSize) => checked((int)Math.Round(wordSize * 2.5D, MidpointRounding.AwayFromZero));

    private static uint ToWordBorderSize(int rtfWidth) => checked((uint)Math.Round(rtfWidth / 2.5D, MidpointRounding.AwayFromZero));

    private static void CopyCellParagraphs(WordTableCell source, RtfTableCell destination, RtfDocument document, Dictionary<string, int> revisionAuthorIndexes, int tableDepth) {
        foreach (OfficeXmlNode child in WordInlineCollections.FlattenBlocks(source.Node().Elements(), expandControls: true)) {
            if (!child.IsModelElement()) continue;
            if (child.IsW("p")) {
                WordParagraph wordParagraph = source.Document.ParagraphView(child);
                RtfParagraph paragraph = destination.AddParagraph();
                CopyParagraphFormatting(wordParagraph, paragraph, document);
                AppendFormattedRuns(wordParagraph, paragraph, document, revisionAuthorIndexes);
            } else if (child.IsW("tbl")) {
                WordTable nestedWordTable = WordConverterNodes.CreateTable(source.Document, child);
                RtfTable nested = destination.AddTable(0, GetColumnCount(nestedWordTable));
                CopyTable(nestedWordTable, nested, document, revisionAuthorIndexes, tableDepth + 1);
            }
        }

        if (destination.Blocks.Count == 0) {
            destination.AddParagraph();
        }
    }

    private static int GetColumnCount(WordTable table) {
        int columnCount = table.Rows.Select(row => row.GetCells(readOnly: true).Count).DefaultIfEmpty(0).Max();
        return Math.Max(1, columnCount);
    }

    private static void AppendTable(WordDocument document, RtfTable source, RtfDocument rtfDocument, RtfWordNumberingPlan numbering) {
        WordTable table = document.AddTable(GetRowCount(source), GetColumnCount(source));
        ApplyTable(source, table, rtfDocument, numbering);
    }

    private static void AppendTable(WordSection section, RtfTable source, RtfDocument rtfDocument, RtfWordNumberingPlan numbering) {
        WordTable table = section.AddTable(GetRowCount(source), GetColumnCount(source));
        ApplyTable(source, table, rtfDocument, numbering);
    }

    private static void ApplyTable(RtfTable source, WordTable destination, RtfDocument rtfDocument, RtfWordNumberingPlan numbering) {
        destination.Style = WordTableStyle.TableNormal;
        destination.StyleDetails!.CustomBorders(topStyle: WordBorderStyle.Nil, bottomStyle: WordBorderStyle.Nil,
            leftStyle: WordBorderStyle.Nil, rightStyle: WordBorderStyle.Nil,
            insideHStyle: WordBorderStyle.Nil, insideVStyle: WordBorderStyle.Nil);
        int? cellGap = GetUniformTableCellGap(source);
        ApplyTableCellGap(destination, cellGap);
        ApplyUniformTableLeftIndent(source, destination, cellGap);
        ApplyUniformTableAlignment(source, destination);
        ApplyUniformTablePreferredWidth(source, destination);
        RtfTableGrid grid = RtfTableGrid.Create(source);
        for (int rowIndex = 0; rowIndex < source.Rows.Count; rowIndex++) {
            RtfTableRow sourceRow = source.Rows[rowIndex];
            WordTableRow destinationRow = destination.Rows[rowIndex];
            destinationRow.RepeatHeaderRow = sourceRow.RepeatHeader;
            destinationRow.AllowRowBreakAcrossPages = !sourceRow.KeepTogether;
            destinationRow.Height= ((sourceRow.HeightTwips) is { } wordLength11622 ? global::OfficeIMO.OfficeLength.Points((wordLength11622) / 20D) : (global::OfficeIMO.OfficeLength?)null);
            int previousBoundary = sourceRow.LeftIndentTwips ?? 0;
            for (int cellIndex = 0; cellIndex < sourceRow.Cells.Count && cellIndex < destinationRow.Cells.Count; cellIndex++) {
                RtfTableCell sourceCell = sourceRow.Cells[cellIndex];
                WordTableCell destinationCell = destinationRow.Cells[cellIndex];
                ApplyCellWidth(sourceCell, destinationCell, ref previousBoundary);
                ApplyCellProperties(sourceCell, sourceRow, destinationCell, rtfDocument);
                ApplyCellParagraphs(sourceCell, destinationCell, rtfDocument, numbering);
            }
            if (grid.Edges != null && sourceRow.Cells.Count > 0) ApplyRowGrid(destinationRow, grid.Edges, grid.Rows[rowIndex]);
        }
        if (grid.Edges != null) {
            destination.GridColumnWidths = grid.Edges.Skip(1).Select((edge, column) => RtfNativeUnits.FromTwips(edge - grid.Edges[column])).ToArray();
        }
    }

    /// <summary>Gives cells that cross other rows' edges a column span and drops the cells the row does not have.</summary>
    private static void ApplyRowGrid(WordTableRow row, IReadOnlyList<int> edges, IReadOnlyList<RtfTableGridCell> cells) {
        List<WordTableCell> destination = row.Cells.ToList();
        for (int index = destination.Count - 1; index >= cells.Count; index--) destination[index].Remove();
        for (int index = 0; index < cells.Count; index++) {
            if (cells[index].OwnColumnSpan < 2) continue;
            destination[index].AddTableCellProperties();
            WordXmlEdits.ReplaceChild(destination[index].PropertiesNode(), "gridSpan", WordXml.TableCellPropertiesOrder)
                .SetAttribute(WordXml.W, "val", cells[index].OwnColumnSpan.ToString(CultureInfo.InvariantCulture));
        }
        int before = cells[0].Column;
        if (before == 0) return;
        OfficeXmlNode node = row.Node();
        OfficeXmlNode properties = node.WChild("trPr");
        if (properties.IsNone) {
            properties = node.CreateElement(WordXml.W, "trPr");
            OfficeXmlNode exception = node.WChild("tblPrEx");
            if (exception.Exists) exception.InsertAfterSelf(properties);
            else node.InsertBefore(properties, node.FirstChild);
        }
        OfficeXmlNode reference = properties.FirstChild;
        OfficeXmlNode columns = properties.CreateElement(WordXml.W, "gridBefore");
        columns.SetAttribute(WordXml.W, "val", before.ToString(CultureInfo.InvariantCulture));
        properties.InsertBefore(columns, reference);
        OfficeXmlNode width = properties.CreateElement(WordXml.W, "wBefore");
        width.SetAttribute(WordXml.W, "w", (edges[before] - edges[0]).ToString(CultureInfo.InvariantCulture));
        width.SetAttribute(WordXml.W, "type", "dxa");
        properties.InsertBefore(width, reference);
    }

    private static int? GetWordTableLeftIndent(WordTable table) {
        OfficeXmlNode indentation = table.PropertiesNode().ModelChild("tblInd");
        if (indentation.WAttr("type") != "dxa") {
            return null;
        }

        return WordXml.ParseInt32(indentation.WAttr("w"));
    }

    /// <summary>Recovers an RTF half-gap only from symmetric direct dxa margins and a reversible indent.</summary>
    private static int? GetWordTableCellGap(WordTable table) {
        int? left = GetWordTableLeftPadding(table);
        int? right = GetWordTableRightPadding(table);
        if (!left.HasValue || left.Value < 0 || left != right) {
            return null;
        }

        OfficeXmlNode indentation = table.PropertiesNode().ModelChild("tblInd");
        if (indentation.Exists &&
            (indentation.WAttr("type") != "dxa" || indentation.WAttr("w") == null)) {
            return null;
        }
        long sourceIndent = (long)(WordXml.ParseInt32(indentation.WAttr("w")) ?? 0) - GetWordTableGapIndentAdjustment(table, left.Value);
        return sourceIndent >= int.MinValue && sourceIndent <= int.MaxValue ? left : null;
    }

    /// <summary>Legacy Word placement offsets the inline grid by its leading cell margin; modern placement does not.</summary>
    private static int GetWordTableGapIndentAdjustment(WordTable table, int gap) =>
        table.Document.SourceFormat == WordFileFormat.Doc ||
        (int)table.Document.CompatibilitySettings.CompatibilityMode < (int)WordCompatibilityMode.Word2013
            ? gap : 0;

    private static int? GetWordTableLeftPadding(WordTable table) {
        OfficeXmlNode margin = table.PropertiesNode().ModelChild("tblCellMar").ModelChild("left");
        return margin.IsNone ? GetInheritedTablePadding(table, "left") : margin.WAttr("type") == "dxa" ? WordXml.ParseInt16(margin.WAttr("w")) : null;
    }

    private static int? GetWordTableRightPadding(WordTable table) {
        OfficeXmlNode margin = table.PropertiesNode().ModelChild("tblCellMar").ModelChild("right");
        return margin.IsNone ? GetInheritedTablePadding(table, "right") : margin.WAttr("type") == "dxa" ? WordXml.ParseInt16(margin.WAttr("w")) : null;
    }

    /// <summary>The margin of the table's cells from its table style, or Word's own default.</summary>
    private static int? GetInheritedTablePadding(WordTable table, string side) {
        WordTableCell? cell = table.Rows.SelectMany(row => row.GetCells(readOnly: true))
            .FirstOrDefault(candidate => candidate.PropertiesNode().ModelChild("tcMar").IsNone);
        return cell == null ? null : WordRunFormatting.ResolveTableCellMarginTwips(cell, table, side);
    }

    /// <summary>Only an explicit uniform nonnegative gap can become a shared Word table margin.</summary>
    private static int? GetUniformTableCellGap(RtfTable source) {
        if (source.Rows.Count == 0 || source.Rows.Any(row => !row.CellGapTwips.HasValue)) {
            return null;
        }
        int gap = source.Rows[0].CellGapTwips!.Value;
        if (gap < 0 || !TryToInt16(gap, out _) || source.Rows.Any(row => row.CellGapTwips != gap)) {
            return null;
        }
        return gap;
    }

    /// <summary>RTF row gaps are cell margins, not Word spacing between separated cells.</summary>
    private static void ApplyTableCellGap(WordTable destination, int? gap) {
        destination.CheckTableProperties();
        OfficeXmlNode properties = destination.PropertiesNode();
        properties.ModelChild("tblCellSpacing").Remove();
        OfficeXmlNode margins = properties.GetOrAddChild(WordXml.W, "tblCellMar", WordXml.TablePropertiesOrder);
        string width = ((short)(gap ?? 0)).ToString(CultureInfo.InvariantCulture);
        OfficeXmlNode left = WordXmlEdits.ReplaceChild(margins, "left", WordXml.TableCellMarginsOrder);
        left.SetAttribute(WordXml.W, "w", width);
        left.SetAttribute(WordXml.W, "type", "dxa");
        OfficeXmlNode right = WordXmlEdits.ReplaceChild(margins, "right", WordXml.TableCellMarginsOrder);
        right.SetAttribute(WordXml.W, "w", width);
        right.SetAttribute(WordXml.W, "type", "dxa");
    }

    private static void ApplyUniformTableLeftIndent(RtfTable source, WordTable destination, int? gap) {
        if (source.Rows.Count == 0) {
            return;
        }
        // Rows that start further right skip grid columns instead.
        int? sourceIndent = source.Rows.Min(row => row.LeftIndentTwips);
        if (source.Rows.Any(row => row.LeftIndentTwips.HasValue != sourceIndent.HasValue) ||
            (!sourceIndent.HasValue && !gap.HasValue)) {
            return;
        }
        long indent = (long)(sourceIndent ?? 0) + GetWordTableGapIndentAdjustment(destination, gap ?? 0);
        if (indent < int.MinValue || indent > int.MaxValue) {
            return;
        }

        destination.CheckTableProperties();
        OfficeXmlNode properties = destination.PropertiesNode();
        if (indent == 0) {
            properties.ModelChild("tblInd").Remove();
            return;
        }
        OfficeXmlNode indentation = WordXmlEdits.ReplaceChild(properties, "tblInd", WordXml.TablePropertiesOrder);
        indentation.SetAttribute(WordXml.W, "w", ((int)indent).ToString(CultureInfo.InvariantCulture));
        indentation.SetAttribute(WordXml.W, "type", "dxa");
    }

    private static void ApplyUniformTableAlignment(RtfTable source, WordTable destination) {
        if (source.Rows.Count == 0 || source.Rows.Any(row => !row.Alignment.HasValue)) {
            return;
        }

        OfficeHorizontalAlignment firstAlignment = source.Rows[0].Alignment!.Value;
        if (source.Rows.Any(row => row.Alignment!.Value != firstAlignment)) {
            return;
        }

        destination.Alignment = ToWordTableAlignment(firstAlignment);
    }

    private static void ApplyUniformTablePreferredWidth(RtfTable source, WordTable destination) {
        if (source.Rows.Count == 0 || source.Rows.Any(row => !row.PreferredWidth.HasValue && !row.PreferredWidthUnit.HasValue)) {
            return;
        }

        int? firstWidth = source.Rows[0].PreferredWidthValue;
        RtfTableWidthUnit? firstUnit = source.Rows[0].PreferredWidthUnit;
        if (source.Rows.Any(row => row.PreferredWidthValue != firstWidth || row.PreferredWidthUnit != firstUnit)) {
            return;
        }

        ApplyNativeTablePreference(destination, firstUnit, firstWidth);
    }

    // Preserve partial RTF declarations rather than inventing a missing measurement or unit.
    private static void ApplyNativeTablePreference(WordTable destination, RtfTableWidthUnit? unit, int? value) {
        destination.CheckTableProperties();
        OfficeXmlNode properties = destination.PropertiesNode();
        OfficeXmlNode existing = properties.ModelChild("tblW");
        OfficeXmlNode native = existing.Exists ? existing.Clone() : properties.CreateElement(WordXml.W, "tblW");
        string? type = ToWordTableWidthUnit(unit);
        if (type != null) native.SetAttribute(WordXml.W, "type", type);
        if (value.HasValue) native.SetAttribute(WordXml.W, "w", value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (existing.IsNone) {
            properties.InsertOrdered(native, WordXml.TablePropertiesOrder);
        } else {
            properties.InsertBefore(native, existing);
            existing.Remove();
        }
        destination.RefreshGrid();
    }

    private static void ApplyCellWidth(RtfTableCell source, WordTableCell destination, ref int previousBoundary) {
        if (!source.RightBoundaryTwips.HasValue) {
            return;
        }

        int width = source.RightBoundaryTwips.Value - previousBoundary;
        previousBoundary = source.RightBoundaryTwips.Value;
        if (width <= 0) {
            return;
        }

        destination.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)width * 635));
    }

    private static void ApplyCellProperties(RtfTableCell source, RtfTableRow row, WordTableCell destination, RtfDocument document) {
        destination.HorizontalMerge = ToWordMergedCellValue(source.HorizontalMerge);
        destination.VerticalMerge = ToWordMergedCellValue(source.VerticalMerge);
        destination.VerticalAlignment = ToWordCellVerticalAlignment(source.VerticalAlignment);
        destination.TextDirection = ToWordCellTextDirection(source.TextFlow);
        ApplyCellPreferredWidth(source, destination);
        destination.WrapText = !source.NoWrap;
        destination.FitText = source.FitText;
        if (source.BackgroundColorIndex.HasValue) {
            string? color = GetColorHex(document, source.BackgroundColorIndex.Value);
            if (!string.IsNullOrWhiteSpace(color)) {
                destination.ShadingFillValue = color!;
            }
        }

        OfficeXmlNode shading;
        if (source.ShadingForegroundColorIndex.HasValue) {
            string? color = GetColorHex(document, source.ShadingForegroundColorIndex.Value);
            if (!string.IsNullOrWhiteSpace(color)) {
                shading = GetOrCreateCellShading(destination);
                shading.SetAttribute(WordXml.W, "color", color!);
            }
        }

        WordShadingPattern? pattern = ToWordShadingPercent(source.ShadingPatternPercent) ?? ToWordShadingPattern(source.ShadingPattern);
        if (pattern.HasValue) {
            shading = GetOrCreateCellShading(destination);
            shading.SetAttribute(WordXml.W, "val", pattern.Value.ToOpenXmlToken());
        }

        ApplyCellPadding(source, row, destination);
        ApplyCellBorders(source, destination, document);
    }

    private static void ApplyCellPreferredWidth(RtfTableCell source, WordTableCell destination) {
        if (!source.PreferredWidthUnit.HasValue && !source.PreferredWidthValue.HasValue) return;
        destination.AddTableCellProperties();
        OfficeXmlNode properties = destination.PropertiesNode();
        OfficeXmlNode existing = properties.ModelChild("tcW");
        OfficeXmlNode native = existing.Exists ? existing.Clone() : properties.CreateElement(WordXml.W, "tcW");
        string? type = ToWordTableWidthUnit(source.PreferredWidthUnit);
        if (type != null) native.SetAttribute(WordXml.W, "type", type);
        if (source.PreferredWidthValue.HasValue) native.SetAttribute(WordXml.W, "w", source.PreferredWidthValue.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
        if (existing.IsNone) {
            properties.InsertOrdered(native, WordXml.TableCellPropertiesOrder);
        } else {
            properties.InsertBefore(native, existing);
            existing.Remove();
        }
    }

    private static OfficeXmlNode GetOrCreateCellShading(WordTableCell cell) {
        cell.AddTableCellProperties();
        return cell.PropertiesNode().GetOrAddChild(WordXml.W, "shd", WordXml.TableCellPropertiesOrder);
    }

    private static void ApplyCellPadding(RtfTableCell source, RtfTableRow row, WordTableCell destination) {
        if (TryToInt16(source.PaddingTopTwips ?? row.PaddingTopTwips ?? 0, out short top)) {
            destination.PaddingTop = global::OfficeIMO.OfficeLength.Points((top) / 20D);
        }
        if (TryToInt16(source.PaddingBottomTwips ?? row.PaddingBottomTwips ?? 0, out short bottom)) {
            destination.PaddingBottom = global::OfficeIMO.OfficeLength.Points((bottom) / 20D);
        }

        // Omitted horizontal padding inherits the table gap; explicit cell values, including zero, override row values.
        destination.PaddingLeft= ((TryToInt16(source.PaddingLeftTwips ?? row.PaddingLeftTwips, out short left)
            ? left : (short?)null) is { } wordLength21241 ? global::OfficeIMO.OfficeLength.Points((wordLength21241) / 20D) : (global::OfficeIMO.OfficeLength?)null);
        destination.PaddingRight= ((TryToInt16(source.PaddingRightTwips ?? row.PaddingRightTwips, out short right)
            ? right : (short?)null) is { } wordLength21391 ? global::OfficeIMO.OfficeLength.Points((wordLength21391) / 20D) : (global::OfficeIMO.OfficeLength?)null);
    }

    private static void ApplyCellBorders(RtfTableCell source, WordTableCell destination, RtfDocument document) {
        ApplyCellBorder(source.TopBorder, style => destination.Borders.TopStyle = style, width => destination.Borders.TopSize = WordBorderLengths.FromSize(width), color => destination.Borders.TopColorValue = color, document);
        ApplyCellBorder(source.LeftBorder, style => destination.Borders.LeftStyle = style, width => destination.Borders.LeftSize = WordBorderLengths.FromSize(width), color => destination.Borders.LeftColorValue = color, document);
        ApplyCellBorder(source.BottomBorder, style => destination.Borders.BottomStyle = style, width => destination.Borders.BottomSize = WordBorderLengths.FromSize(width), color => destination.Borders.BottomColorValue = color, document);
        ApplyCellBorder(source.RightBorder, style => destination.Borders.RightStyle = style, width => destination.Borders.RightSize = WordBorderLengths.FromSize(width), color => destination.Borders.RightColorValue = color, document);
        ApplyCellBorder(source.TopLeftToBottomRightBorder, style => destination.Borders.TopLeftToBottomRightStyle = style, width => destination.Borders.TopLeftToBottomRightSize = WordBorderLengths.FromSize(width), color => destination.Borders.TopLeftToBottomRightColorValue = color, document);
        ApplyCellBorder(source.TopRightToBottomLeftBorder, style => destination.Borders.TopRightToBottomLeftStyle = style, width => destination.Borders.TopRightToBottomLeftSize = WordBorderLengths.FromSize(width), color => destination.Borders.TopRightToBottomLeftColorValue = color, document);
    }

    private static void ApplyCellBorder(RtfTableCellBorder source, Action<WordBorderStyle?> setStyle, Action<uint?> setWidth, Action<string?> setColor, RtfDocument document) {
        if (!source.HasAnyValue) {
            return;
        }

        setStyle(ToWordBorderStyle(source.Style));
        if (source.WidthTwips.HasValue && source.WidthTwips.Value >= 0) {
            setWidth(ToWordBorderSize(source.WidthTwips.Value));
        }

        if (source.ColorIndex.HasValue) {
            string? color = GetColorHex(document, source.ColorIndex.Value);
            if (!string.IsNullOrWhiteSpace(color)) {
                setColor(color);
            }
        }
    }

    private static void ApplyCellParagraphs(RtfTableCell source, WordTableCell destination, RtfDocument rtfDocument, RtfWordNumberingPlan numbering) {
        if (source.Blocks.Count == 0) {
            destination.AddParagraph(removeExistingParagraphs: true);
            return;
        }

        bool first = true;
        foreach (IRtfBlock block in source.Blocks) {
            if (block is RtfParagraph sourceParagraph) {
                WordParagraph paragraph = destination.AddParagraph(removeExistingParagraphs: first);
                ApplyParagraphFormatting(paragraph, sourceParagraph, rtfDocument, numbering);
                AppendRuns(paragraph, sourceParagraph, rtfDocument, numbering);
                first = false;
            } else if (block is RtfTable nestedTable) {
                WordTable wordNestedTable = destination.AddTable(GetRowCount(nestedTable), GetColumnCount(nestedTable), WordTableStyle.TableGrid, removePrecedingParagraph: first);
                ApplyTable(nestedTable, wordNestedTable, rtfDocument, numbering);
                first = false;
            } else if (block is RtfShape shape && HasWordText(shape)) {
                AppendShape(destination.AddParagraph(removeExistingParagraphs: first), shape, rtfDocument, numbering);
                first = false;
            }
        }
    }

    private static int GetRowCount(RtfTable table) {
        return Math.Max(1, table.Rows.Count);
    }

    private static int GetColumnCount(RtfTable table) {
        int columnCount = table.Rows.Select(row => row.Cells.Count).DefaultIfEmpty(0).Max();
        return Math.Max(1, columnCount);
    }

    private static RtfTableCellMerge ToRtfCellMerge(WordCellMerge? value) {
        if (value == WordCellMerge.Restart) return RtfTableCellMerge.First;
        if (value == WordCellMerge.Continue) return RtfTableCellMerge.Continue;
        return RtfTableCellMerge.None;
    }

    private static WordCellMerge? ToWordMergedCellValue(RtfTableCellMerge merge) {
        if (merge == RtfTableCellMerge.First) return WordCellMerge.Restart;
        if (merge == RtfTableCellMerge.Continue) return WordCellMerge.Continue;
        return null;
    }

    private static OfficeTextVerticalAlignment? ToRtfCellVerticalAlignment(OfficeTextVerticalAlignment? value) {
        if (value == OfficeTextVerticalAlignment.Center) return OfficeTextVerticalAlignment.Center;
        if (value == OfficeTextVerticalAlignment.Bottom) return OfficeTextVerticalAlignment.Bottom;
        if (value == OfficeTextVerticalAlignment.Top) return OfficeTextVerticalAlignment.Top;
        return null;
    }

    private static OfficeTextVerticalAlignment? ToWordCellVerticalAlignment(OfficeTextVerticalAlignment? value) {
        if (value == OfficeTextVerticalAlignment.Center) return OfficeTextVerticalAlignment.Center;
        if (value == OfficeTextVerticalAlignment.Bottom) return OfficeTextVerticalAlignment.Bottom;
        if (value == OfficeTextVerticalAlignment.Top) return OfficeTextVerticalAlignment.Top;
        return null;
    }

    private static RtfTableCellTextFlow? ToRtfCellTextFlow(WordTextDirection? value) {
        if (value == WordTextDirection.LeftToRightTopToBottom) return RtfTableCellTextFlow.LeftToRightTopToBottom;
        if (value == WordTextDirection.TopToBottomRightToLeft) return RtfTableCellTextFlow.TopToBottomRightToLeft;
        if (value == WordTextDirection.BottomToTopLeftToRight) return RtfTableCellTextFlow.BottomToTopLeftToRight;
        if (value == WordTextDirection.LeftToRightTopToBottomRotated) return RtfTableCellTextFlow.LeftToRightTopToBottomVertical;
        if (value == WordTextDirection.TopToBottomRightToLeftRotated) return RtfTableCellTextFlow.TopToBottomRightToLeftVertical;
        return null;
    }

    private static WordTextDirection? ToWordCellTextDirection(RtfTableCellTextFlow? value) {
        if (value == RtfTableCellTextFlow.LeftToRightTopToBottom) return WordTextDirection.LeftToRightTopToBottom;
        if (value == RtfTableCellTextFlow.TopToBottomRightToLeft) return WordTextDirection.TopToBottomRightToLeft;
        if (value == RtfTableCellTextFlow.BottomToTopLeftToRight) return WordTextDirection.BottomToTopLeftToRight;
        if (value == RtfTableCellTextFlow.LeftToRightTopToBottomVertical) return WordTextDirection.LeftToRightTopToBottomRotated;
        if (value == RtfTableCellTextFlow.TopToBottomRightToLeftVertical) return WordTextDirection.TopToBottomRightToLeftRotated;
        return null;
    }

    private static OfficeHorizontalAlignment? ToRtfTableAlignment(OfficeHorizontalAlignment? value) {
        if (value == OfficeHorizontalAlignment.Center) return OfficeHorizontalAlignment.Center;
        if (value == OfficeHorizontalAlignment.Right) return OfficeHorizontalAlignment.Right;
        if (value == OfficeHorizontalAlignment.Left) return OfficeHorizontalAlignment.Left;
        return null;
    }

    private static RtfTableWidthUnit? ToRtfTableWidthUnit(OfficeXmlNode width) {
        if (width.IsNone) return null;
        string? type = WordConverterNodes.NativeTableWidthType(width);
        if (type == null) throw new NotSupportedException("Unsupported Word preferred-width type: " + width.WAttr("type"));
        // Lexical percentages remain relative in RTF even if the native unit was omitted.
        if (width.WAttr("w")?.Trim().EndsWith("%", StringComparison.Ordinal) == true) return RtfTableWidthUnit.Percent;
        if (width.WAttr("type") == null) return null;
        if (type == "auto") return RtfTableWidthUnit.Auto;
        if (type == "dxa") return RtfTableWidthUnit.Twips;
        if (type == "pct") return RtfTableWidthUnit.Percent;
        return null;
    }

    private static int? ToRtfPreferredWidthValue(OfficeXmlNode width) {
        if (width.WAttr("w") == null) return null;
        return WordConverterNodes.TableWidthNumericValue(width) ?? WordConverterNodes.ReadTableWidth(width)?.ToNativeValue();
    }

    private static OfficeHorizontalAlignment? ToWordTableAlignment(OfficeHorizontalAlignment? value) {
        if (value == OfficeHorizontalAlignment.Center) return OfficeHorizontalAlignment.Center;
        if (value == OfficeHorizontalAlignment.Right) return OfficeHorizontalAlignment.Right;
        if (value == OfficeHorizontalAlignment.Left) return OfficeHorizontalAlignment.Left;
        return null;
    }

    // Width units are w:type tokens.
    private static string? ToWordTableWidthUnit(RtfTableWidthUnit? value) {
        if (value == RtfTableWidthUnit.Auto) return "auto";
        if (value == RtfTableWidthUnit.Twips) return "dxa";
        if (value == RtfTableWidthUnit.Percent) return "pct";
        return null;
    }

    private static WordBorderStyle? ToWordBorderStyle(RtfBorderStyle value) {
        switch (value) {
            case RtfBorderStyle.Double:
                return WordBorderStyle.Double;
            case RtfBorderStyle.Dotted:
                return WordBorderStyle.Dotted;
            case RtfBorderStyle.Dashed:
                return WordBorderStyle.Dashed;
            case RtfBorderStyle.Single:
                return WordBorderStyle.Single;
            default:
                return WordBorderStyle.Nil;
        }
    }

    private static bool TryToInt16(int? value, out short result) {
        result = 0;
        if (!value.HasValue || value.Value < short.MinValue || value.Value > short.MaxValue) {
            return false;
        }

        result = (short)value.Value;
        return true;
    }

    private static int GetOrAddColor(RtfDocument document, byte red, byte green, byte blue) {
        for (int index = 0; index < document.Colors.Count; index++) {
            RtfColor color = document.Colors[index];
            if (!color.IsAutomatic && color.Red == red && color.Green == green && color.Blue == blue) {
                return index + 1;
            }
        }

        return document.AddColor(red, green, blue);
    }

    private static string? GetColorHex(RtfDocument document, int colorIndex) {
        RtfColor? color = document.GetColor(colorIndex);
        return color == null ? null : $"{color.Red:X2}{color.Green:X2}{color.Blue:X2}";
    }

    private static bool TryParseHexColor(string value, out byte red, out byte green, out byte blue) {
        string hex = value.Trim().TrimStart('#');
        red = 0;
        green = 0;
        blue = 0;
        if (hex.Length != 6) {
            return false;
        }

        return byte.TryParse(hex.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out red) &&
            byte.TryParse(hex.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out green) &&
            byte.TryParse(hex.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out blue);
    }
}
