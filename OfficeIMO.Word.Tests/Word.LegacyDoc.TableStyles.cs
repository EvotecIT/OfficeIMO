using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleCornerPrecedenceAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocCornerPrecedenceTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Corner Precedence Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(new TableStyleRowBandSize { Val = 1 }));
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" })) {
                        Type = TableStyleOverrideValues.NorthWestCell
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" })) {
                        Type = TableStyleOverrideValues.Band1Horizontal
                    });
                    document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(style);

                    WordTable table = document.AddTable(3, 2, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    table._table.TableProperties.TableLook = new TableLook {
                        FirstRow = true,
                        FirstColumn = true,
                        LastRow = false,
                        LastColumn = false,
                        NoHorizontalBand = false,
                        NoVerticalBand = true
                    };
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);
                    table.Rows[2].Cells[0].AddParagraph("A3", removeExistingParagraphs: true);
                    table.Rows[2].Cells[1].AddParagraph("B3", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[1].Cells[1].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[2].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[2].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresWholeTableConditionAsWordDoesAndKeepsFirstRowFormatting() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocWholeTableConditional";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Whole Table Conditional" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" })) {
                        Type = TableStyleOverrideValues.WholeTable
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(style);

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    table._table.TableProperties.TableLook = new TableLook {
                        FirstRow = true,
                        FirstColumn = false,
                        LastRow = false,
                        LastColumn = false,
                        NoHorizontalBand = true,
                        NoVerticalBand = true
                    };
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[1].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_ToBytes_RejectsUnknownConditionalTableStyleTypeEvenWithoutFormatting() {
            const string styleId = "NativeDocUnknownConditional";
            using WordDocument document = WordDocument.Create();
            var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
            style.Append(new StyleName { Val = "Native DOC Unknown Conditional" });
            style.Append(new BasedOn { Val = "TableNormal" });
            style.Append(new TableStyleProperties { Type = new DocumentFormat.OpenXml.EnumValue<TableStyleOverrideValues> { InnerText = "diagonalCell" } });
            document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(style);
            WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
            table._table.TableProperties!.TableStyle = new TableStyle { Val = styleId };

            NotSupportedException exception = Assert.Throws<NotSupportedException>(() => document.ToBytes(WordFileFormat.Doc));

            Assert.Contains("Unsupported conditional type: diagonalCell", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleBasedOnCustomLayoutStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseLayoutTable";
            const string childStyleId = "NativeDocInheritedLayoutTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Layout Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleTableProperties(
                        new TableJustification { Val = TableRowAlignmentValues.Right },
                        new TableIndentation { Width = 720, Type = TableWidthUnitValues.Dxa },
                        new TableWidth { Width = "3750", Type = TableWidthUnitValues.Pct },
                        new DocumentFormat.OpenXml.Wordprocessing.TableLayout { Type = TableLayoutValues.Fixed },
                        new TableCellMarginDefault(
                            new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                            new TableCellLeftMargin { Width = 180, Type = TableWidthValues.Dxa },
                            new BottomMargin { Width = "160", Type = TableWidthUnitValues.Dxa },
                            new TableCellRightMargin { Width = 300, Type = TableWidthValues.Dxa }),
                        new TableCellSpacing { Width = "240", Type = TableWidthUnitValues.Dxa }));

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Layout Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });
                    childStyle.Append(new StyleTableProperties(
                        new TableWidth { Width = "2160", Type = TableWidthUnitValues.Dxa },
                        new TableCellMarginDefault(
                            new TableCellLeftMargin { Width = 360, Type = TableWidthValues.Dxa })));

                    Styles styles = document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                    styles.Append(baseStyle);
                    styles.Append(childStyle);

                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = childStyleId };
                    table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    table.Rows[0].Cells[0].AddParagraph("Inherited layout", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    table.Rows[0].Cells[1].AddParagraph("Merged margins", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(WordTableAlignment.Right, reloadedTable.Alignment);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), reloadedTable.StyleDetails!.TableIndentation);
                Assert.Equal(WordTableWidthKind.Length, reloadedTable.Width?.Kind);
                Assert.Equal(2160, reloadedTable.Width?.ToNativeValue());
                Assert.Equal(WordTableLayoutMode.Fixed, reloadedTable.LayoutMode);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), reloadedTable.StyleDetails.CellSpacing);

                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Inherited layout", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(row.Cells[0].MarginTop?.ToTwips())));
                Assert.Equal((short)360, checked((short?)(row.Cells[0].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(row.Cells[0].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(row.Cells[0].MarginRight?.ToTwips())));
                Assert.Equal("Merged margins", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal((short)360, checked((short?)(row.Cells[1].MarginLeft?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleInheritedBandSizeAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseBandSizeTable";
            const string childStyleId = "NativeDocInheritedBandSizeTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Band Size Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleTableProperties(new TableStyleRowBandSize { Val = 2 }));

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Band Size Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });
                    childStyle.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" })) {
                        Type = TableStyleOverrideValues.Band1Horizontal
                    });

                    Styles styles = document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                    styles.Append(baseStyle);
                    styles.Append(childStyle);

                    WordTable table = document.AddTable(4, 1, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = childStyleId };
                    table._table.TableProperties.TableLook = new TableLook {
                        FirstRow = false,
                        FirstColumn = false,
                        LastRow = false,
                        LastColumn = false,
                        NoHorizontalBand = false,
                        NoVerticalBand = true
                    };

                    for (int row = 0; row < 4; row++) {
                        table.Rows[row].Cells[0].AddParagraph($"R{row + 1}", removeExistingParagraphs: true);
                    }

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[2].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[3].Cells[0].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleInheritedParagraphAndRunFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseTextFormattingTable";
            const string childStyleId = "NativeDocInheritedTextFormattingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Text Formatting Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new Indentation { Left = "360" }));
                    baseStyle.Append(new StyleRunProperties(
                        new Bold(),
                        new Color { Val = "FF0000" },
                        new FontSize { Val = "28" }));

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Text Formatting Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });
                    childStyle.Append(new StyleParagraphProperties(
                        new SpacingBetweenLines { After = "240" }));
                    childStyle.Append(new StyleRunProperties(
                        new Italic(),
                        new Color { Val = "0000FF" }));

                    Styles styles = document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                    styles.Append(baseStyle);
                    styles.Append(childStyle);

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = childStyleId };
                    table.Rows[0].Cells[0].AddParagraph("Inherited text", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph paragraph = Assert.Single(Assert.Single(reloadedTable.Rows).Cells[0].Paragraphs);
                Assert.Equal("Inherited text", paragraph.Text);
                Assert.Equal(WordParagraphAlignment.Center, paragraph.ParagraphAlignment);
                Assert.Equal(360, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
                Assert.Equal(240, checked((int?)(paragraph.LineSpacingAfter?.ToTwips())));
                Assert.True(paragraph.Bold);
                Assert.True(paragraph.Italic);
                Assert.Equal(OfficeColor.Parse("0000FF"), paragraph.Color);
                Assert.Equal(14, paragraph.FontSize?.ToPoints());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleInheritedConditionalFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseConditionalTable";
            const string childStyleId = "NativeDocInheritedConditionalTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Conditional Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleTableProperties(new TableStyleRowBandSize { Val = 1 }));
                    baseStyle.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    baseStyle.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" })) {
                        Type = TableStyleOverrideValues.Band1Horizontal
                    });

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Conditional Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });
                    childStyle.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });

                    Styles styles = document._wordprocessingDocument!.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
                    styles.Append(baseStyle);
                    styles.Append(childStyle);

                    WordTable table = document.AddTable(3, 1, WordTableStyle.TableNormal);
                    table._table.TableProperties!.TableStyle = new TableStyle { Val = childStyleId };
                    table._table.TableProperties.TableLook = new TableLook {
                        FirstRow = true,
                        FirstColumn = false,
                        LastRow = false,
                        LastColumn = false,
                        NoHorizontalBand = false,
                        NoVerticalBand = true
                    };
                    table.Rows[0].Cells[0].AddParagraph("Header", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("Band", removeExistingParagraphs: true);
                    table.Rows[2].Cells[0].AddParagraph("Plain", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("Header", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal("Band", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal("Plain", reloadedTable.Rows[2].Cells[0].Paragraphs[0].Text);
                Assert.Null(reloadedTable.Rows[2].Cells[0].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }
    }
}
