using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word.Legacy;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.LegacyDoc;
using OfficeIMO.Word.LegacyDoc.Model;
using OfficeIMO.Core.Internal;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OpenMcdf;
using Xunit;
using Charts = DocumentFormat.OpenXml.Drawing.Charts;
using Version = OpenMcdf.Version;
using StorageModeFlags = OpenMcdf.StorageModeFlags;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void LegacyDoc_LoadResult_ProjectsCapturedProjectionExceptionAsTypedFailure() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Projection source");
            using LegacyDocLoadResult parsed = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));
            using var failed = new LegacyDocLoadResult(
                document: null,
                parsed.LegacyDocument,
                new InvalidDataException("Projection failed."));

            OfficeDiagnostic diagnostic = Assert.Single(
                failed.Diagnostics,
                item => item.Code == "doc-projection-failed");

            Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
            Assert.True(failed.HasLoss);
            Assert.True(failed.HasImportErrors);
            Assert.ThrowsAny<OfficeConversionException>(failed.ThrowIfLoss);
            Assert.Throws<InvalidOperationException>(() => failed.EnsureNoImportErrors());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsPlainTextParagraphs() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("First paragraph", "Second paragraph");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal(2, result.ImportReport.ParagraphCount);
            Assert.Equal(2, result.Document.Paragraphs.Count);
            Assert.Equal("First paragraph", result.Document.Paragraphs[0].Text);
            Assert.Equal("Second paragraph", result.Document.Paragraphs[1].Text);
            Assert.True(result.Document.SourceFormat == WordFileFormat.Doc);
            Assert.Null(result.Document.FilePath);

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(result.Document.ToBytes()));
            Assert.Equal("First paragraph", reloaded.Paragraphs[0].Text);
            Assert.Equal("Second paragraph", reloaded.Paragraphs[1].Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_UsesUnsupportedFieldDisplayTextWithoutLeakingInstructions() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc(
                "Prefix \u0013 MERGEFIELD CustomerName \u0014Visible Result\u0015 suffix",
                "Empty \u0013 MERGEFIELD CustomerName \u0014\u0015 suffix",
                "Instruction only \u0013 MERGEFIELD CustomerName \u0015 suffix");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Prefix Visible Result suffix", result.Document.Paragraphs[0].Text);
            Assert.Equal("Empty  suffix", result.Document.Paragraphs[1].Text);
            Assert.Equal("Instruction only  suffix", result.Document.Paragraphs[2].Text);
            Assert.DoesNotContain("MERGEFIELD", string.Concat(result.Document.Paragraphs.Select(paragraph => paragraph.Text)));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleTable() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithTable();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(2, table.Rows.Count);
            Assert.Equal(2, table.Rows[0].Cells.Count);
            Assert.Equal("A1", table.Rows[0].Cells[0].Paragraphs[0].Text);
            Assert.Equal("B1", table.Rows[0].Cells[1].Paragraphs[0].Text);
            Assert.Equal("A2", table.Rows[1].Cells[0].Paragraphs[0].Text);
            Assert.Equal("B2", table.Rows[1].Cells[1].Paragraphs[0].Text);
            Assert.Equal(WordTableStyle.TableNormal, table.Style);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsExplicitTableMarkerTrailingEmptyCell() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithExplicitTableMarkersAndTrailingEmptyCell();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(2, row.Cells.Count);
            Assert.Equal("A1", row.Cells[0].Paragraphs[0].Text);
            Assert.Equal(string.Empty, row.Cells[1].Paragraphs[0].Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsMultiParagraphTableCell() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithMultiParagraphTableCell();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(2, row.Cells.Count);
            Assert.Equal(2, row.Cells[0].Paragraphs.Count);
            Assert.Equal("A1 first", row.Cells[0].Paragraphs[0].Text);
            Assert.Equal("A1 second", row.Cells[0].Paragraphs[1].Text);
            Assert.Equal("B1", row.Cells[1].Paragraphs[0].Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellWidthsFromRowDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellWidths();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(1440, row.Cells[0].Width?.ToNativeValue());
            Assert.Equal(WordTableWidthKind.Length, row.Cells[0].Width?.Kind);
            Assert.Equal(2880, row.Cells[1].Width?.ToNativeValue());
            Assert.Equal(WordTableWidthKind.Length, row.Cells[1].Width?.Kind);
        }

        [Theory]
        [InlineData(-720, true)]
        [InlineData(720, false)]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableRowHeightFromRowDefinition(int rowHeightOperand, bool expectExactHeight) {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableRowHeight(rowHeightOperand);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(720, checked((int?)(row.Height?.ToTwips())));
            TableRowHeight rowHeight = Assert.Single(new TableRow(Encoding.UTF8.GetString(row.RowNode.OuterXml())).TableRowProperties!.Elements<TableRowHeight>());
            Assert.Equal(expectExactHeight ? HeightRuleValues.Exact : HeightRuleValues.AtLeast, rowHeight.HeightType!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableRowHeaderAndNoSplitFlagsFromRowDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableRowFlags(rowCantSplit: true, rowIsHeader: true);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.False(row.AllowRowToBreakAcrossPages);
            Assert.True(row.RepeatHeaderRowAtTheTopOfEachPage);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableAlignmentFromRowDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableAlignment();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(WordTableAlignment.Center, table.Alignment);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableIndentationFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableIndentation();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), table.StyleDetails!.TableIndentation);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(1440, row.Cells[0].Width?.ToNativeValue());
            Assert.Equal(1440, row.Cells[1].Width?.ToNativeValue());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTablePreferredWidthAndAutofitFromRowDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTablePreferredWidthAndAutofit();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(WordTableWidthKind.Length, table.Width?.Kind);
            Assert.Equal(4320, table.Width?.ToNativeValue());
            Assert.Equal(WordTableLayoutMode.AutoFit, table.LayoutMode);
            Assert.Equal(WordTableLayoutMode.AutoFit, table.LayoutMode);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsHorizontalMergedTableCellsFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithHorizontalMergedTableCells();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.MergedTableCell);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(2, row.Cells.Count);
            Assert.Equal(WordCellMerge.Restart, row.Cells[0].HorizontalMerge);
            Assert.Equal(WordCellMerge.Continue, row.Cells[1].HorizontalMerge);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsVerticalMergedTableCellsFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithVerticalMergedTableCells();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.MergedTableCell);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(2, table.Rows.Count);
            Assert.Equal(WordCellMerge.Restart, table.Rows[0].Cells[0].VerticalMerge);
            Assert.Equal(WordCellMerge.Continue, table.Rows[1].Cells[0].VerticalMerge);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellVerticalAlignmentFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellVerticalAlignment();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(OfficeTextVerticalAlignment.Center, row.Cells[0].VerticalAlignment);
            Assert.Equal(OfficeTextVerticalAlignment.Bottom, row.Cells[1].VerticalAlignment);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellTextLayoutFlagsFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellTextLayoutFlags();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.True(row.Cells[0].FitText);
            Assert.True(row.Cells[0].WrapText);
            Assert.True(row.Cells[0].HideMark);
            Assert.False(row.Cells[1].FitText);
            Assert.False(row.Cells[1].WrapText);
            Assert.False(row.Cells[1].HideMark);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellTextDirectionsFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellTextDirections();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(WordTextDirection.TopToBottomRightToLeft, row.Cells[0].TextDirection);
            Assert.Equal(WordTextDirection.BottomToTopLeftToRight, row.Cells[1].TextDirection);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellMarginsFromPaddingSprms() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellMargins();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal((short)120, checked((short?)(row.Cells[0].MarginTop?.ToTwips())));
            Assert.Null(checked((short?)(row.Cells[0].MarginLeft?.ToTwips())));
            Assert.Equal((short)160, checked((short?)(row.Cells[0].MarginBottom?.ToTwips())));
            Assert.Null(checked((short?)(row.Cells[0].MarginRight?.ToTwips())));
            Assert.Equal((short)120, checked((short?)(row.Cells[1].MarginTop?.ToTwips())));
            Assert.Equal((short)240, checked((short?)(row.Cells[1].MarginLeft?.ToTwips())));
            Assert.Equal((short)160, checked((short?)(row.Cells[1].MarginBottom?.ToTwips())));
            Assert.Equal((short)300, checked((short?)(row.Cells[1].MarginRight?.ToTwips())));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellSpacingFromSpacingSprm() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellSpacing();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), table.StyleDetails!.CellSpacing);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellShadingFromShd80Sprms() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellShading();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(OfficeColor.Parse("FF0000"), row.Cells[0].ShadingFillColor);
            Assert.Equal(OfficeColor.Parse("FFFF00"), row.Cells[1].ShadingFillColor);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellBordersFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithTableCellBorders();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(WordBorderStyle.Single, row.Cells[0].Borders.TopStyle);
            Assert.Equal(OfficeColor.Parse("FF0000"), row.Cells[0].Borders.TopColor);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), row.Cells[0].Borders.TopSize);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(2), row.Cells[0].Borders.TopSpace);
            Assert.Equal(WordBorderStyle.Double, row.Cells[1].Borders.RightStyle);
            Assert.Equal(OfficeColor.Parse("0000FF"), row.Cells[1].Borders.RightColor);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), row.Cells[1].Borders.RightSize);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsInvalidMergedTableCellsFromTableDefinition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithInvalidMergedTableCellDefinition();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures);
            Assert.Equal(DocUnsupportedFeatureKind.MergedTableCell, feature.Kind);
            Assert.Equal("doc-merged-table-cells-present", feature.Code);
            Assert.Equal("PAPX:sprmTDefTable", feature.DetailCode);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.MergedTableCell]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-merged-table-cells-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByDetail["MergedTableCell|doc-merged-table-cells-present|PAPX:sprmTDefTable"]);
            Assert.Contains(result.Document.LegacyDocUnsupportedFeatures, item => item.Code == "doc-merged-table-cells-present");
            OfficeConversionReport commonResult = result;
            OfficeDiagnostic diagnostic = Assert.Single(
                commonResult.Diagnostics,
                item => item.Code == feature.Code && item.LossKind == OfficeConversionLossKind.Omission);
            Assert.Equal("PAPX:sprmTDefTable", diagnostic.Location);
            Assert.True(result.Summary.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(commonResult.ThrowIfLoss);
            Assert.ThrowsAny<OfficeConversionException>(result.Summary.ThrowIfLoss);

            WordTable table = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(table.Rows);
            Assert.Equal(2, row.Cells.Count);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleNestedTableDescriptors() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithSimpleNestedTable();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.NestedTable);
            Assert.False(result.ImportReport.UnsupportedFeaturesByKind.ContainsKey(DocUnsupportedFeatureKind.NestedTable));

            Assert.Equal(2, result.Document.TablesIncludingNestedTables.Count);
            WordTable outerTable = Assert.Single(result.Document.Tables);
            WordTableRow row = Assert.Single(outerTable.Rows);
            Assert.Equal(2, row.Cells.Count);
            Assert.Contains(row.Cells[0].Paragraphs, paragraph => paragraph.Text == "Outer A");
            WordTable nestedTable = Assert.Single(row.Cells[0].NestedTables);
            Assert.True(nestedTable.IsNestedTable);
            Assert.Equal("Inner A", Assert.Single(nestedTable.Rows[0].Cells[0].Paragraphs).Text);
            Assert.Contains(row.Cells[1].Paragraphs, paragraph => paragraph.Text == "Outer B");
            Assert.Empty(row.Cells[1].NestedTables);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsBookmarkOnlyParagraphBeforeNestedTable() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithBookmarkBeforeSimpleNestedTable();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordTable outerTable = Assert.Single(result.Document.Tables);
            WordTable nestedTable = Assert.Single(outerTable.Rows[0].Cells[0].NestedTables);
            var bookmarkStart = nestedTable.TableNode.PreviousSibling;
            var bookmarkEnd = nestedTable.TableNode.NextSibling;
            const int w = OfficeIMO.Word.OpenXml.WordXml.W;
            Assert.True(bookmarkStart.Is(w, "bookmarkStart"));
            Assert.True(bookmarkEnd.Is(w, "bookmarkEnd"));
            Assert.Equal("NestedTableBookmark", bookmarkStart.Attribute(w, "name"));
            string id = Assert.IsType<string>(bookmarkStart.Attribute(w, "id"));
            Assert.Equal(id, bookmarkEnd.Attribute(w, "id"));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsDeepNestedTableDescriptors() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithDeepNestedTableDescriptors();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures);
            Assert.Equal(DocUnsupportedFeatureKind.NestedTable, feature.Kind);
            Assert.Equal("doc-nested-tables-present", feature.Code);
            Assert.Equal("PAPX:sprmPItap", feature.DetailCode);
            Assert.Contains("maximum table depth 3", feature.Description, StringComparison.Ordinal);
            Assert.Contains("inner table", feature.Description, StringComparison.Ordinal);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.NestedTable]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-nested-tables-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByDetail["NestedTable|doc-nested-tables-present|PAPX:sprmPItap"]);
            Assert.Contains(result.Document.LegacyDocUnsupportedFeatures, item => item.Code == "doc-nested-tables-present");
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFormattedTableCellRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithFormattedTableCell();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordParagraph firstCellRun = table.Rows[0].Cells[0].Paragraphs[0];
            WordParagraph secondCellRun = table.Rows[0].Cells[1].Paragraphs[0];
            Assert.Equal("A1", firstCellRun.Text);
            Assert.True(firstCellRun.Bold);
            Assert.Equal("B1", secondCellRun.Text);
            Assert.False(secondCellRun.Bold);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTableCellParagraphFormatting() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithFormattedTableCellParagraph();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            WordTable table = Assert.Single(result.Document.Tables);
            WordParagraph firstCellParagraph = table.Rows[0].Cells[0].Paragraphs[0];
            WordParagraph secondCellParagraph = table.Rows[0].Cells[1].Paragraphs[0];
            Assert.Equal("A1", firstCellParagraph.Text);
            Assert.Equal(WordParagraphAlignment.Center, firstCellParagraph.Alignment);
            Assert.Equal(120, checked((int?)(firstCellParagraph.LineSpacingAfter?.ToTwips())));
            Assert.Equal(360, checked((int?)(firstCellParagraph.IndentationBefore?.ToTwips())));
            Assert.Equal("B1", secondCellParagraph.Text);
            Assert.Null(secondCellParagraph.Alignment);
            Assert.Null(checked((int?)(secondCellParagraph.LineSpacingAfter?.ToTwips())));
            Assert.Null(checked((int?)(secondCellParagraph.IndentationBefore?.ToTwips())));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsTabsAsWordTabRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Left\tRight");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Paragraph paragraph = Assert.Single(WordPartXml.Body(result.Document).Elements<Paragraph>());
            Assert.Single(paragraph.Descendants<TabChar>());
            Assert.DoesNotContain(paragraph.Descendants<Text>(), text => text.Text.Contains('\t'));
            Assert.Equal(new[] { "Left", "Right" }, paragraph.Descendants<Text>().Select(text => text.Text).ToArray());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsLineAndPageBreaksAsWordBreakRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Line\vBreak\u000EColumn\fPage");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Paragraph paragraph = Assert.Single(WordPartXml.Body(result.Document).Elements<Paragraph>());
            Break[] breaks = paragraph.Descendants<Break>().ToArray();
            Assert.Equal(3, breaks.Length);
            Assert.Null(breaks[0].Type);
            Assert.Equal(BreakValues.Column, breaks[1].Type!.Value);
            Assert.Equal(BreakValues.Page, breaks[2].Type!.Value);
            Assert.DoesNotContain(paragraph.Descendants<Text>(), text => text.Text.Contains('\v') || text.Text.Contains('\u000E') || text.Text.Contains('\f'));
            Assert.Equal(new[] { "Line", "Break", "Column", "Page" }, paragraph.Descendants<Text>().Select(text => text.Text).ToArray());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsDocumentPropertiesAndCustomProperties() {
            DateTime created = new DateTime(2026, 6, 29, 8, 0, 0, DateTimeKind.Utc);
            DateTime modified = new DateTime(2026, 6, 29, 9, 15, 0, DateTimeKind.Utc);
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithDocumentProperties(created, modified, "Metadata paragraph");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal(14, result.ImportReport.DocumentPropertyCount);
            Assert.Equal("Legacy DOC Metadata Title", result.Document.Properties.Title);
            Assert.Equal("Legacy DOC metadata subject", result.Document.Properties.Subject);
            Assert.Equal("OfficeIMO Legacy Import", result.Document.Properties.Author);
            Assert.Equal("doc, metadata, officeimo", result.Document.Properties.Keywords);
            Assert.Equal("OLE SummaryInformation comments", result.Document.Properties.Description);
            Assert.Equal("Legacy Category", result.Document.Properties.Category);
            AssertSameInstant(created, result.Document.Properties.Created);
            AssertSameInstant(modified, result.Document.Properties.Modified);
            Assert.Equal("EvotecIT", result.Document.ApplicationProperties.Company);
            Assert.Equal("Document Manager", result.Document.ApplicationProperties.Manager);
            Assert.Equal("Ready", result.Document.CustomProperties["ReleaseStatus"].Text);
            Assert.True(result.Document.CustomProperties["Reviewed"].Bool);
            Assert.Equal(2003, result.Document.CustomProperties["Ticket"].NumberInteger);
            Assert.Equal(5000000000L, result.Document.CustomProperties["ArchiveId"].Value);

            using WordDocument converted = WordDocument.Load(new MemoryStream(result.Document.ToBytes()));
            Assert.False(converted.SourceFormat == WordFileFormat.Doc);
            Assert.Equal("Legacy DOC Metadata Title", converted.Properties.Title);
            Assert.Equal("EvotecIT", converted.ApplicationProperties.Company);
            Assert.Equal("Ready", converted.CustomProperties["ReleaseStatus"].Text);
            Assert.True(converted.CustomProperties["Reviewed"].Bool);
            Assert.Equal(2003, converted.CustomProperties["Ticket"].NumberInteger);
            Assert.Equal(5000000000L, converted.CustomProperties["ArchiveId"].Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsBinaryCustomDocumentProperty() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithBinaryCustomDocumentProperty("Binary metadata");
            byte[] expectedPayload = { 1, 2, 3, 4 };
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Empty(result.UnsupportedFeatures);
                Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "doc-ole-custom-document-property-unsupported");
                OfficeCustomProperty binaryProperty = result.Document.CustomProperties["BinaryPayload"];
                Assert.Equal(OfficeCustomPropertyType.Binary, binaryProperty.PropertyType);
                Assert.Equal(expectedPayload, binaryProperty.Binary);

                result.Document.Save(docxPath);
                using (WordprocessingDocument package = WordprocessingDocument.Open(docxPath, false)) {
                    CustomDocumentProperty binary = package.CustomFilePropertiesPart!.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "BinaryPayload");
                    Assert.NotNull(binary.VTBlob);
                    Assert.Equal(Convert.ToBase64String(expectedPayload), binary.VTBlob!.Text);
                }

                using (WordDocument reloadedDocx = WordDocument.Load(docxPath)) {
                    OfficeCustomProperty reloadedProperty = reloadedDocx.CustomProperties["BinaryPayload"];
                    Assert.Equal(OfficeCustomPropertyType.Binary, reloadedProperty.PropertyType);
                    Assert.Equal(expectedPayload, reloadedProperty.Binary);
                }

                result.Document.Save(docPath);
                using WordDocument reloadedDoc = WordDocument.Load(docPath);
                OfficeCustomProperty nativeProperty = reloadedDoc.CustomProperties["BinaryPayload"];
                Assert.Equal(OfficeCustomPropertyType.Binary, nativeProperty.PropertyType);
                Assert.Equal(expectedPayload, nativeProperty.Binary);
            } finally {
                DeleteIfExists(docxPath);
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsDirectBoldItalicRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithDirectCharacterFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] runs = result.Document.Paragraphs.ToArray();
            Assert.Equal(3, runs.Length);
            Assert.Equal("plain ", runs[0].Text);
            Assert.False(runs[0].Bold);
            Assert.False(runs[0].Italic);
            Assert.Equal("bold ", runs[1].Text);
            Assert.True(runs[1].Bold);
            Assert.NotNull(runs[1].RunXml()?.RunProperties?.BoldComplexScript);
            Assert.False(runs[1].Italic);
            Assert.Equal("italic", runs[2].Text);
            Assert.False(runs[2].Bold);
            Assert.True(runs[2].Italic);
            Assert.NotNull(runs[2].RunXml()?.RunProperties?.ItalicComplexScript);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsDirectUnderlineSizeColorStrikeVerticalHighlightAndSpacingRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithExtendedDirectCharacterFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] runs = result.Document.Paragraphs.ToArray();
            Assert.Equal(19, runs.Length);
            Assert.Equal("plain ", runs[0].Text);
            Assert.Null(runs[0].Underline);
            Assert.False(runs[0].Strikethrough);
            Assert.False(runs[0].DoubleStrikethrough);
            Assert.False(runs[0].Outline);
            Assert.False(runs[0].Shadow);
            Assert.False(runs[0].Emboss);
            Assert.Null(runs[0].RunXml()?.RunProperties?.Imprint);
            Assert.Null(runs[0].RunXml()?.RunProperties?.Vanish);
            Assert.Null(runs[0].RunXml()?.RunProperties?.NoProof);
            Assert.Equal(WordCapsStyle.None, runs[0].CapsStyle);
            Assert.Null(runs[0].VerticalTextAlignment);
            Assert.Null(runs[0].Highlight);
            Assert.Equal("under ", runs[1].Text);
            Assert.Equal(WordUnderlineStyle.Single, runs[1].Underline);
            Assert.Equal("sized ", runs[2].Text);
            Assert.Equal(14, runs[2].FontSize?.ToPoints());
            FontSizeComplexScript complexScriptSize = Assert.IsType<FontSizeComplexScript>(runs[2].RunXml()?.RunProperties?.FontSizeComplexScript);
            Assert.Equal("28", complexScriptSize.Val!.Value);
            Assert.Equal("red ", runs[3].Text);
            Assert.Equal(OfficeColor.Parse("FF0000"), runs[3].Color);
            Assert.Equal("strike ", runs[4].Text);
            Assert.True(runs[4].Strikethrough);
            Assert.Equal("double ", runs[5].Text);
            Assert.True(runs[5].DoubleStrikethrough);
            Assert.Equal("outline ", runs[6].Text);
            Assert.True(runs[6].Outline);
            Assert.Equal("shadow ", runs[7].Text);
            Assert.True(runs[7].Shadow);
            Assert.Equal("emboss ", runs[8].Text);
            Assert.True(runs[8].Emboss);
            Assert.Equal("imprint ", runs[9].Text);
            Assert.NotNull(runs[9].RunXml()?.RunProperties?.Imprint);
            Assert.Equal("hidden ", runs[10].Text);
            Assert.NotNull(runs[10].RunXml()?.RunProperties?.Vanish);
            Assert.Equal("proof ", runs[11].Text);
            Assert.NotNull(runs[11].RunXml()?.RunProperties?.NoProof);
            Assert.Equal("caps ", runs[12].Text);
            Assert.Equal(WordCapsStyle.Caps, runs[12].CapsStyle);
            Assert.Equal("small ", runs[13].Text);
            Assert.Equal(WordCapsStyle.SmallCaps, runs[13].CapsStyle);
            Assert.Equal("super ", runs[14].Text);
            Assert.Equal(WordVerticalTextPosition.Superscript, runs[14].VerticalTextAlignment);
            Assert.Equal("sub ", runs[15].Text);
            Assert.Equal(WordVerticalTextPosition.Subscript, runs[15].VerticalTextAlignment);
            Assert.Equal("mark ", runs[16].Text);
            Assert.Equal(WordHighlightColor.Yellow, runs[16].Highlight);
            Assert.Equal("space ", runs[17].Text);
            Assert.Equal(OfficeLength.Emus(80L * 635), runs[17].Spacing);
            Assert.Equal("direct", runs[18].Text);
            Assert.Equal(OfficeColor.Parse("336699"), runs[18].Color);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsDirectExplicitOffRunFormatting() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleRunFormattingAndDirectExplicitOffRunFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph run = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("direct off", run.Text);
            Assert.Equal("LegacyDocInheritedRunStyle", run.StyleId);
            Assert.False(run.Bold);
            Assert.False(run.Italic);
            Assert.False(run.Strikethrough);
            Assert.False(run.DoubleStrikethrough);
            Assert.False(run.Outline);
            Assert.False(run.Shadow);
            Assert.False(run.Emboss);
            Assert.False(run.DoNotCheckSpellingOrGrammar);
            Assert.Equal(WordCapsStyle.None, run.CapsStyle);

            RunProperties runProperties = Assert.IsType<RunProperties>(run.RunXml()?.RunProperties);
            Assert.False(Assert.IsType<Bold>(runProperties.GetFirstChild<Bold>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<BoldComplexScript>(runProperties.GetFirstChild<BoldComplexScript>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Italic>(runProperties.GetFirstChild<Italic>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<ItalicComplexScript>(runProperties.GetFirstChild<ItalicComplexScript>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Strike>(runProperties.GetFirstChild<Strike>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<DoubleStrike>(runProperties.GetFirstChild<DoubleStrike>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Outline>(runProperties.GetFirstChild<Outline>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Shadow>(runProperties.GetFirstChild<Shadow>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Emboss>(runProperties.GetFirstChild<Emboss>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Imprint>(runProperties.GetFirstChild<Imprint>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Vanish>(runProperties.GetFirstChild<Vanish>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<NoProof>(runProperties.GetFirstChild<NoProof>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<Caps>(runProperties.GetFirstChild<Caps>()).Val?.Value ?? true);
            Assert.False(Assert.IsType<SmallCaps>(runProperties.GetFirstChild<SmallCaps>()).Val?.Value ?? true);
            Assert.Equal(UnderlineValues.None, runProperties.GetFirstChild<Underline>()?.Val?.Value);
            Assert.Equal(HighlightColorValues.None, runProperties.GetFirstChild<Highlight>()?.Val?.Value);
            Assert.Equal(VerticalPositionValues.Baseline, runProperties.GetFirstChild<VerticalTextAlignment>()?.Val?.Value);

            Style style = Assert.Single(
                WordPartXml.Styles(result.Document).Elements<Style>(),
                styleDefinition => styleDefinition.StyleId == "LegacyDocInheritedRunStyle");
            StyleRunProperties styleRunProperties = Assert.IsType<StyleRunProperties>(style.StyleRunProperties);
            Assert.NotNull(styleRunProperties.GetFirstChild<Bold>());
            Assert.NotNull(styleRunProperties.GetFirstChild<BoldComplexScript>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Italic>());
            Assert.NotNull(styleRunProperties.GetFirstChild<ItalicComplexScript>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Strike>());
            Assert.NotNull(styleRunProperties.GetFirstChild<DoubleStrike>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Outline>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Shadow>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Emboss>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Imprint>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Vanish>());
            Assert.NotNull(styleRunProperties.GetFirstChild<NoProof>());
            Assert.NotNull(styleRunProperties.GetFirstChild<Caps>());
            Assert.Equal(UnderlineValues.Single, styleRunProperties.GetFirstChild<Underline>()?.Val?.Value);
            Assert.Equal(VerticalPositionValues.Superscript, styleRunProperties.GetFirstChild<VerticalTextAlignment>()?.Val?.Value);

            using var saved = new MemoryStream(result.Document.ToBytes(WordFileFormat.Docx), writable: false);
            using WordprocessingDocument reopened = WordprocessingDocument.Open(saved, isEditable: false);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(reopened));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFontFamilyRunsThroughFontTable() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithFontFamilyFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] runs = result.Document.Paragraphs.ToArray();
            Assert.Equal(2, runs.Length);
            Assert.Equal("plain ", runs[0].Text);
            Assert.Null(runs[0].FontFamily);
            Assert.Equal("font", runs[1].Text);
            Assert.Equal("Courier New", runs[1].FontFamily);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphAlignment() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphAlignment();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(3, paragraphs.Length);
            Assert.Equal("left", paragraphs[0].Text);
            Assert.Null(paragraphs[0].Alignment);
            Assert.Equal("center", paragraphs[1].Text);
            Assert.Equal(WordParagraphAlignment.Center, paragraphs[1].Alignment);
            Assert.Equal("right", paragraphs[2].Text);
            Assert.Equal(WordParagraphAlignment.Right, paragraphs[2].Alignment);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphSpacingAndIndentation() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphSpacingAndIndentation();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(3, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.Null(checked((int?)(paragraphs[0].LineSpacingBefore?.ToTwips())));
            Assert.Null(checked((int?)(paragraphs[0].IndentationBefore?.ToTwips())));
            Assert.Equal("formatted", paragraphs[1].Text);
            Assert.Equal(240, checked((int?)(paragraphs[1].LineSpacingBefore?.ToTwips())));
            Assert.Equal(120, checked((int?)(paragraphs[1].LineSpacingAfter?.ToTwips())));
            Assert.Equal(360, paragraphs[1].NativeLineSpacingValue);
            Assert.Equal(720, checked((int?)(paragraphs[1].IndentationBefore?.ToTwips())));
            Assert.Equal(360, checked((int?)(paragraphs[1].IndentationAfter?.ToTwips())));
            Assert.Equal(240, checked((int?)(paragraphs[1].IndentationFirstLine?.ToTwips())));
            Assert.Equal("hanging", paragraphs[2].Text);
            Assert.Equal(720, checked((int?)(paragraphs[2].IndentationBefore?.ToTwips())));
            Assert.Equal(360, checked((int?)(paragraphs[2].IndentationHanging?.ToTwips())));
            Assert.Null(checked((int?)(paragraphs[2].IndentationFirstLine?.ToTwips())));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphPaginationFlags() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphPaginationFlags();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.False(paragraphs[0].KeepLinesTogether);
            Assert.False(paragraphs[0].KeepWithNext);
            Assert.False(paragraphs[0].PageBreakBefore);
            Assert.False(paragraphs[0].AvoidWidowAndOrphan);
            Assert.Equal("pagination", paragraphs[1].Text);
            Assert.True(paragraphs[1].KeepLinesTogether);
            Assert.True(paragraphs[1].KeepWithNext);
            Assert.True(paragraphs[1].PageBreakBefore);
            Assert.True(paragraphs[1].AvoidWidowAndOrphan);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphShading() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphShading();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.Null(paragraphs[0].ShadingFillColor);
            Assert.Equal("shaded", paragraphs[1].Text);
            Assert.Equal(OfficeColor.Parse("FF0000"), paragraphs[1].ShadingFillColor);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphBorders() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphBorders();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.Null(paragraphs[0].Borders.TopStyle);
            Assert.Equal("bordered", paragraphs[1].Text);
            Assert.Equal(WordBorderStyle.Single, paragraphs[1].Borders.TopStyle);
            Assert.Equal(OfficeColor.Parse("FF0000"), paragraphs[1].Borders.TopColor);
            Assert.Equal(OfficeLength.Points(0.5), paragraphs[1].Borders.TopSize);
            Assert.Equal(OfficeLength.Points(2), paragraphs[1].Borders.TopSpace);
            Assert.Equal(WordBorderStyle.Double, paragraphs[1].Borders.LeftStyle);
            Assert.Equal(OfficeColor.Parse("0000FF"), paragraphs[1].Borders.LeftColor);
            Assert.Equal(OfficeLength.Points(1), paragraphs[1].Borders.LeftSize);
            Assert.Equal(WordBorderStyle.Dotted, paragraphs[1].Borders.BottomStyle);
            Assert.Equal(OfficeColor.Parse("000000"), paragraphs[1].Borders.BottomColor);
            Assert.Equal(OfficeLength.Points(0.625), paragraphs[1].Borders.BottomSize);
            Assert.Equal(WordBorderStyle.Dashed, paragraphs[1].Borders.RightStyle);
            Assert.Equal(OfficeColor.Parse("00FF00"), paragraphs[1].Borders.RightColor);
            Assert.Equal(OfficeLength.Points(0.75), paragraphs[1].Borders.RightSize);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphTabStops() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphTabStops();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(3, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.Empty(paragraphs[0].TabStops);
            Assert.Equal("tabs", paragraphs[1].Text);
            Assert.Equal(3, paragraphs[1].TabStops.Count);
            Assert.Equal(OfficeLength.Points(72), paragraphs[1].TabStops[0].Position);
            Assert.Equal(WordTabAlignment.Left, paragraphs[1].TabStops[0].Alignment);
            Assert.Equal(WordTabLeader.None, paragraphs[1].TabStops[0].Leader);
            Assert.Equal(OfficeLength.Points(144), paragraphs[1].TabStops[1].Position);
            Assert.Equal(WordTabAlignment.Decimal, paragraphs[1].TabStops[1].Alignment);
            Assert.Equal(WordTabLeader.Dot, paragraphs[1].TabStops[1].Leader);
            Assert.Equal(OfficeLength.Points(216), paragraphs[1].TabStops[2].Position);
            Assert.Equal(WordTabAlignment.Right, paragraphs[1].TabStops[2].Alignment);
            Assert.Equal(WordTabLeader.Underscore, paragraphs[1].TabStops[2].Leader);
            Assert.Equal("clear", paragraphs[2].Text);
            Assert.Equal(2, paragraphs[2].TabStops.Count);
            Assert.Equal(OfficeLength.Points(72), paragraphs[2].TabStops[0].Position);
            Assert.Equal(WordTabAlignment.Clear, paragraphs[2].TabStops[0].Alignment);
            Assert.Equal(OfficeLength.Points(108), paragraphs[2].TabStops[1].Position);
            Assert.Equal(WordTabAlignment.Bar, paragraphs[2].TabStops[1].Alignment);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleNumberedParagraphs() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithSimpleNumberedParagraphs();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(3, paragraphs.Length);
            Assert.Equal("plain", paragraphs[0].Text);
            Assert.False(paragraphs[0].IsListItem);
            Assert.Equal("numbered one", paragraphs[1].Text);
            Assert.True(paragraphs[1].IsListItem);
            Assert.Equal(0, paragraphs[1].ListItemLevel);
            Assert.Equal("numbered nested", paragraphs[2].Text);
            Assert.True(paragraphs[2].IsListItem);
            Assert.Equal(1, paragraphs[2].ListItemLevel);

            Numbering numbering = WordPartXml.Numbering(result.Document)!;
            Assert.Contains(numbering.Elements<NumberingInstance>(), instance => instance.NumberID?.Value == 1);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleLevelParagraphNumbering() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleLevelParagraphNumbering();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("style numbered", paragraph.Text);
            Assert.Equal("LegacyDocStyleNumbered", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style style = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == "LegacyDocStyleNumbered");
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(style.StyleParagraphProperties);
            NumberingProperties numberingProperties = Assert.IsType<NumberingProperties>(paragraphProperties.GetFirstChild<NumberingProperties>());
            Assert.Equal(2, numberingProperties.NumberingLevelReference!.Val!.Value);
            Assert.Equal(4, numberingProperties.NumberingId!.Val!.Value);

            Numbering numbering = WordPartXml.Numbering(result.Document)!;
            Assert.Contains(numbering.Elements<NumberingInstance>(), instance => instance.NumberID?.Value == 4);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsBuiltInStyleLevelParagraphNumbering() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithBuiltInStyleLevelParagraphNumbering();
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("built-in style numbered", paragraph.Text);
            Assert.Equal(WordParagraphStyles.Heading1, paragraph.Style);

            Styles styles = WordPartXml.Styles(result.Document);
            Style style = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == headingStyleId);
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(style.StyleParagraphProperties);
            NumberingProperties numberingProperties = Assert.IsType<NumberingProperties>(paragraphProperties.GetFirstChild<NumberingProperties>());
            Assert.Equal(1, numberingProperties.NumberingLevelReference!.Val!.Value);
            Assert.Equal(5, numberingProperties.NumberingId!.Val!.Value);

            Numbering numbering = WordPartXml.Numbering(result.Document)!;
            Assert.Contains(numbering.Elements<NumberingInstance>(), instance => instance.NumberID?.Value == 5);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphVerticalCharacterAlignment() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphVerticalCharacterAlignment();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("vertical alignment", paragraph.Text);
            Assert.Equal(WordVerticalCharacterAlignment.Center, paragraph.VerticalCharacterAlignmentOnLine);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphOutlineLevel() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphOutlineLevel();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("outline level", paragraph.Text);
            Assert.Equal(2, paragraph.Xml().ParagraphProperties?.OutlineLevel?.Val?.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphSuppressLineNumbers() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphSuppressLineNumbers();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("suppress line numbers", paragraph.Text);
            Assert.NotNull(paragraph.Xml().ParagraphProperties?.GetFirstChild<SuppressLineNumbers>());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphSuppressAutoHyphens() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphSuppressAutoHyphens();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("suppress auto hyphens", paragraph.Text);
            Assert.NotNull(paragraph.Xml().ParagraphProperties?.GetFirstChild<SuppressAutoHyphens>());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphContextualSpacing() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphContextualSpacing();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("contextual spacing", paragraph.Text);
            Assert.NotNull(paragraph.Xml().ParagraphProperties?.GetFirstChild<ContextualSpacing>());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphMirrorIndents() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphMirrorIndents();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("mirror indents", paragraph.Text);
            Assert.NotNull(paragraph.Xml().ParagraphProperties?.GetFirstChild<MirrorIndents>());
        }

        public static IEnumerable<object[]> LegacyDocParagraphTypographyPropertyCases() {
            yield return new object[] { "kinsoku", "kinsoku typography", (ushort)0x2433, typeof(Kinsoku) };
            yield return new object[] { "word wrap", "word wrap typography", (ushort)0x2434, typeof(WordWrap) };
            yield return new object[] { "overflow punctuation", "overflow punctuation", (ushort)0x2435, typeof(OverflowPunctuation) };
            yield return new object[] { "top line punctuation", "top line punctuation", (ushort)0x2436, typeof(TopLinePunctuation) };
            yield return new object[] { "auto space de", "auto space de", (ushort)0x2437, typeof(AutoSpaceDE) };
            yield return new object[] { "auto space dn", "auto space dn", (ushort)0x2438, typeof(AutoSpaceDN) };
        }

        [Theory]
        [MemberData(nameof(LegacyDocParagraphTypographyPropertyCases))]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphTypographyProperties(string _, string text, ushort sprm, Type propertyType) {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphTypographyProperty(text, sprm);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal(text, paragraph.Text);
            AssertParagraphProperty(paragraph.Xml().ParagraphProperties, propertyType);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphBiDi() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithParagraphBiDi();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);

            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("bidirectional paragraph", paragraph.Text);
            Assert.True(paragraph.BiDi);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleLevelParagraphTabStops() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleLevelParagraphTabStops();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("style tabs", paragraph.Text);
            Assert.Equal("LegacyDocTabStyle", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style tabStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocTabStyle");
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(tabStyle.StyleParagraphProperties);
            Tabs tabs = Assert.IsType<Tabs>(paragraphProperties.GetFirstChild<Tabs>());
            TabStop[] tabStops = tabs.Elements<TabStop>().ToArray();
            Assert.Equal(2, tabStops.Length);
            TabStop centerStop = Assert.Single(tabStops, tabStop => tabStop.Position?.Value == 1800);
            Assert.Equal(TabStopValues.Center, centerStop.Val!.Value);
            Assert.Equal(TabStopLeaderCharValues.Dot, centerStop.Leader!.Value);
            TabStop clearStop = Assert.Single(tabStops, tabStop => tabStop.Position?.Value == 3600);
            Assert.Equal(TabStopValues.Clear, clearStop.Val!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleLevelParagraphOutlineLevel() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleLevelParagraphOutlineLevel();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("style outline level", paragraph.Text);
            Assert.Equal("LegacyDocOutlineLevel", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style outlineStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocOutlineLevel");
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(outlineStyle.StyleParagraphProperties);
            OutlineLevel outlineLevel = Assert.IsType<OutlineLevel>(paragraphProperties.GetFirstChild<OutlineLevel>());
            Assert.Equal(3, outlineLevel.Val!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleLevelParagraphLayoutFlags() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleLevelParagraphLayoutFlags();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("style layout flags", paragraph.Text);
            Assert.Equal("LegacyDocParagraphLayoutFlags", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style layoutStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocParagraphLayoutFlags");
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(layoutStyle.StyleParagraphProperties);
            Assert.NotNull(paragraphProperties.GetFirstChild<SuppressAutoHyphens>());
            Assert.NotNull(paragraphProperties.GetFirstChild<ContextualSpacing>());
            Assert.NotNull(paragraphProperties.GetFirstChild<MirrorIndents>());
            Assert.NotNull(paragraphProperties.GetFirstChild<BiDi>());
            Assert.NotNull(paragraphProperties.GetFirstChild<Kinsoku>());
            Assert.NotNull(paragraphProperties.GetFirstChild<WordWrap>());
            Assert.NotNull(paragraphProperties.GetFirstChild<OverflowPunctuation>());
            Assert.NotNull(paragraphProperties.GetFirstChild<TopLinePunctuation>());
            Assert.NotNull(paragraphProperties.GetFirstChild<AutoSpaceDE>());
            Assert.NotNull(paragraphProperties.GetFirstChild<AutoSpaceDN>());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsCustomStyleLevelParagraphFrame() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithCustomStyleLevelParagraphFrame();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("custom frame style", paragraph.Text);
            Assert.Equal("LegacyDocParagraphFrame", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style frameStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocParagraphFrame");
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(frameStyle.StyleParagraphProperties);
            Shading shading = Assert.IsType<Shading>(paragraphProperties.GetFirstChild<Shading>());
            Assert.Equal(ShadingPatternValues.Clear, shading.Val!.Value);
            Assert.Equal("auto", shading.Color!.Value);
            Assert.Equal("FF0000", shading.Fill!.Value);
            ParagraphBorders paragraphBorders = Assert.IsType<ParagraphBorders>(paragraphProperties.GetFirstChild<ParagraphBorders>());
            Assert.Equal(BorderValues.Single, paragraphBorders.TopBorder!.Val!.Value);
            Assert.Equal("FF0000", paragraphBorders.TopBorder.Color!.Value);
            Assert.Equal(4U, paragraphBorders.TopBorder.Size!.Value);
            Assert.Equal(2U, paragraphBorders.TopBorder.Space!.Value);
            Assert.Equal(BorderValues.Double, paragraphBorders.LeftBorder!.Val!.Value);
            Assert.Equal("0000FF", paragraphBorders.LeftBorder.Color!.Value);
            Assert.Equal(8U, paragraphBorders.LeftBorder.Size!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleLevelCapsDoubleStrikeAndVerticalPosition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithStyleLevelCapsDoubleStrikeAndVerticalPosition();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph[] paragraphs = result.Document.Paragraphs.ToArray();
            Assert.Equal(4, paragraphs.Length);
            Assert.Equal("caps style", paragraphs[0].Text);
            Assert.Equal("small style", paragraphs[1].Text);
            Assert.Equal("super style", paragraphs[2].Text);
            Assert.Equal("sub style", paragraphs[3].Text);
            Assert.Equal("LegacyDocCapsDouble", paragraphs[0].StyleId);
            Assert.Equal("LegacyDocSmallCaps", paragraphs[1].StyleId);
            Assert.Equal("LegacyDocSuper", paragraphs[2].StyleId);
            Assert.Equal("LegacyDocSub", paragraphs[3].StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style capsStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocCapsDouble");
            StyleRunProperties capsProperties = Assert.IsType<StyleRunProperties>(capsStyle.StyleRunProperties);
            Assert.NotNull(capsProperties.GetFirstChild<Caps>());
            Assert.NotNull(capsProperties.GetFirstChild<DoubleStrike>());
            Assert.NotNull(capsProperties.GetFirstChild<Outline>());
            Assert.NotNull(capsProperties.GetFirstChild<Shadow>());
            Assert.NotNull(capsProperties.GetFirstChild<Emboss>());
            Assert.NotNull(capsProperties.GetFirstChild<Imprint>());
            Assert.NotNull(capsProperties.GetFirstChild<Vanish>());
            Assert.NotNull(capsProperties.GetFirstChild<NoProof>());

            Style smallCapsStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocSmallCaps");
            StyleRunProperties smallCapsProperties = Assert.IsType<StyleRunProperties>(smallCapsStyle.StyleRunProperties);
            Assert.NotNull(smallCapsProperties.GetFirstChild<SmallCaps>());

            Style superStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocSuper");
            StyleRunProperties superProperties = Assert.IsType<StyleRunProperties>(superStyle.StyleRunProperties);
            VerticalTextAlignment superPosition = Assert.IsType<VerticalTextAlignment>(superProperties.GetFirstChild<VerticalTextAlignment>());
            Assert.Equal(VerticalPositionValues.Superscript, superPosition.Val!.Value);

            Style subStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocSub");
            StyleRunProperties subProperties = Assert.IsType<StyleRunProperties>(subStyle.StyleRunProperties);
            VerticalTextAlignment subPosition = Assert.IsType<VerticalTextAlignment>(subProperties.GetFirstChild<VerticalTextAlignment>());
            Assert.Equal(VerticalPositionValues.Subscript, subPosition.Val!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsCustomStyleLevelUnderlineAndCharacterSpacing() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithCustomStyleLevelUnderlineAndCharacterSpacing();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("style underline spacing", paragraph.Text);
            Assert.Equal("LegacyDocUnderlineSpacing", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style style = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == "LegacyDocUnderlineSpacing");
            StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(style.StyleRunProperties);
            Underline underline = Assert.IsType<Underline>(runProperties.GetFirstChild<Underline>());
            Assert.Equal(UnderlineValues.Single, underline.Val!.Value);
            Spacing spacing = Assert.IsType<Spacing>(runProperties.GetFirstChild<Spacing>());
            Assert.Equal(80, spacing.Val!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsBuiltInStyleLevelFormatting() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithBuiltInStyleLevelFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("built in heading", paragraph.Text);
            Assert.Equal(WordParagraphStyles.Heading1.ToStringStyle(), paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style headingStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == WordParagraphStyles.Heading1.ToStringStyle());
            StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(headingStyle.StyleParagraphProperties);
            Justification justification = Assert.IsType<Justification>(paragraphProperties.GetFirstChild<Justification>());
            Assert.Equal(JustificationValues.Center, justification.Val!.Value);
            SpacingBetweenLines spacing = Assert.IsType<SpacingBetweenLines>(paragraphProperties.GetFirstChild<SpacingBetweenLines>());
            Assert.Equal("240", spacing.Before!.Value);
            Assert.Equal("120", spacing.After!.Value);
            Tabs tabs = Assert.IsType<Tabs>(paragraphProperties.GetFirstChild<Tabs>());
            TabStop[] tabStops = tabs.Elements<TabStop>().ToArray();
            Assert.Equal(2, tabStops.Length);
            Assert.Equal(TabStopValues.Left, tabStops[0].Val!.Value);
            Assert.Equal(1440, tabStops[0].Position!.Value);
            Assert.Equal(TabStopValues.Right, tabStops[1].Val!.Value);
            Assert.Equal(TabStopLeaderCharValues.Underscore, tabStops[1].Leader!.Value);
            Assert.Equal(4320, tabStops[1].Position!.Value);
            Shading shading = Assert.IsType<Shading>(paragraphProperties.GetFirstChild<Shading>());
            Assert.Equal(ShadingPatternValues.Clear, shading.Val!.Value);
            Assert.Equal("auto", shading.Color!.Value);
            Assert.Equal("FF0000", shading.Fill!.Value);
            ParagraphBorders paragraphBorders = Assert.IsType<ParagraphBorders>(paragraphProperties.GetFirstChild<ParagraphBorders>());
            Assert.Equal(BorderValues.Single, paragraphBorders.TopBorder!.Val!.Value);
            Assert.Equal("FF0000", paragraphBorders.TopBorder.Color!.Value);
            Assert.Equal(4U, paragraphBorders.TopBorder.Size!.Value);
            Assert.Equal(2U, paragraphBorders.TopBorder.Space!.Value);
            StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(headingStyle.StyleRunProperties);
            Assert.NotNull(runProperties.GetFirstChild<Bold>());
            Assert.NotNull(runProperties.GetFirstChild<BoldComplexScript>());
            Assert.NotNull(runProperties.GetFirstChild<Outline>());
            Assert.NotNull(runProperties.GetFirstChild<Shadow>());
            Assert.NotNull(runProperties.GetFirstChild<Emboss>());
            Assert.NotNull(runProperties.GetFirstChild<Imprint>());
            Assert.NotNull(runProperties.GetFirstChild<Vanish>());
            Assert.NotNull(runProperties.GetFirstChild<NoProof>());
            Underline underline = Assert.IsType<Underline>(runProperties.GetFirstChild<Underline>());
            Assert.Equal(UnderlineValues.Single, underline.Val!.Value);
            Color color = Assert.IsType<Color>(runProperties.GetFirstChild<Color>());
            Assert.Equal("336699", color.Val!.Value);
            FontSize fontSize = Assert.IsType<FontSize>(runProperties.GetFirstChild<FontSize>());
            Assert.Equal("32", fontSize.Val!.Value);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsStyleInheritanceFromBuiltInStyle() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithInheritedBuiltInStyleFormatting();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            WordParagraph paragraph = Assert.Single(result.Document.Paragraphs);
            Assert.Equal("inherited heading", paragraph.Text);
            Assert.Equal("LegacyDocInheritedHeading", paragraph.StyleId);

            Styles styles = WordPartXml.Styles(result.Document);
            Style headingStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == WordParagraphStyles.Heading1.ToStringStyle());
            BasedOn headingBasedOn = Assert.IsType<BasedOn>(headingStyle.GetFirstChild<BasedOn>());
            Assert.Equal(WordParagraphStyles.Normal.ToStringStyle(), headingBasedOn.Val!.Value);
            StyleParagraphProperties headingParagraphProperties = Assert.IsType<StyleParagraphProperties>(headingStyle.StyleParagraphProperties);
            Justification headingJustification = Assert.IsType<Justification>(headingParagraphProperties.GetFirstChild<Justification>());
            Assert.Equal(JustificationValues.Center, headingJustification.Val!.Value);
            StyleRunProperties headingRunProperties = Assert.IsType<StyleRunProperties>(headingStyle.StyleRunProperties);
            Assert.NotNull(headingRunProperties.GetFirstChild<Bold>());
            Assert.NotNull(headingRunProperties.GetFirstChild<BoldComplexScript>());
            Color headingColor = Assert.IsType<Color>(headingRunProperties.GetFirstChild<Color>());
            Assert.Equal("336699", headingColor.Val!.Value);

            Style childStyle = Assert.Single(styles.Elements<Style>(), style => style.StyleId == "LegacyDocInheritedHeading");
            BasedOn childBasedOn = Assert.IsType<BasedOn>(childStyle.GetFirstChild<BasedOn>());
            Assert.Equal(WordParagraphStyles.Heading1.ToStringStyle(), childBasedOn.Val!.Value);
            StyleRunProperties childRunProperties = Assert.IsType<StyleRunProperties>(childStyle.StyleRunProperties);
            Assert.NotNull(childRunProperties.GetFirstChild<Italic>());
            Assert.NotNull(childRunProperties.GetFirstChild<ItalicComplexScript>());
        }

        [Fact]
        public void LegacyDoc_NormalLoad_RoutesOleDocIntoProjectedWordDocument() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDoc("Normal load"));

                using WordDocument document = WordDocument.Load(docPath);

                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(docPath, document.FilePath);
                WordParagraph paragraph = Assert.Single(document.Paragraphs);
                Assert.Equal("Normal load", paragraph.Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NormalLoad_ParameterlessSaveWritesBackToSourceDocPath() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDoc("Normal save"));

                using (WordDocument document = WordDocument.Load(docPath)) {
                    document.AddParagraph("Saved back");
                    document.Save();
                }

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Text == "Normal save");
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Text == "Saved back");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ImportsWordComDocFixture() {
            string docPath = GetFixtureDoc(Path.Combine("LegacyDocCorpus", "ComSimpleParagraphs.doc"));

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(docPath);

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.True(result.Document.SourceFormat == WordFileFormat.Doc);
            Assert.Null(result.Document.FilePath);

            string[] paragraphs = result.Document.Paragraphs
                .Select(paragraph => paragraph.Text)
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .ToArray();

            Assert.Contains("First COM paragraph", paragraphs);
            Assert.Contains("Second COM paragraph", paragraphs);
        }

        [Fact]
        public void LegacyDoc_CorpusImportReports_MatchCheckedInBaselines() {
            string corpusDirectory = Path.Combine(GetWordTestsProjectRoot(), "Documents", "LegacyDocCorpus");
            string[] docPaths = Directory.GetFiles(corpusDirectory, "*.doc", SearchOption.AllDirectories)
                .Where(path => !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
                .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
                .ToArray();

            Assert.NotEmpty(docPaths);

            bool updateBaselines = IsLegacyDocCorpusBaselineUpdateRequested();
            var missingBaselines = new List<string>();
            foreach (string docPath in docPaths) {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(docPath);
                string actual = NormalizeLegacyDocBaselineText(result.ImportReport.ToMarkdown());
                string baselinePath = Path.ChangeExtension(docPath, ".import-report.md");

                if (updateBaselines) {
                    File.WriteAllText(baselinePath, actual, Encoding.UTF8);
                    continue;
                }

                if (!File.Exists(baselinePath)) {
                    missingBaselines.Add(GetRelativePath(corpusDirectory, baselinePath));
                    continue;
                }

                string expected = NormalizeLegacyDocBaselineText(File.ReadAllText(baselinePath, Encoding.UTF8));
                Assert.Equal(expected, actual);
            }

            Assert.True(
                missingBaselines.Count == 0,
                "Missing legacy DOC corpus baselines. Run with OFFICEIMO_UPDATE_LEGACY_DOC_CORPUS_BASELINES=1 to create: "
                    + string.Join(", ", missingBaselines));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsMissingWordDocumentStream() {
            byte[] docBytes = LegacyDocTestBuilder.CreateCompoundWithoutWordDocumentStream();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            Assert.False(result.HasDocument);
            Assert.True(result.HasImportErrors);
            DocImportDiagnostic diagnostic = Assert.Single(result.NativeDiagnostics);
            Assert.Equal("doc-worddocument-missing", diagnostic.Code);
            Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsUnsupportedPreWord97FibVersion() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFibVersion(0x0065, "Older body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            Assert.False(result.HasDocument);
            Assert.True(result.HasImportErrors);
            DocImportDiagnostic diagnostic = Assert.Single(result.NativeDiagnostics);
            Assert.Equal("doc-fib-invalid", diagnostic.Code);
            Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
            Assert.Contains("Unsupported Word FIB version 0x0065", diagnostic.Message);
            Assert.Equal(1, result.ImportReport.ErrorCount);
            Assert.Equal(1, result.ImportReport.DiagnosticsByCode["doc-fib-invalid"]);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsCompoundStorageAsSupportedMetadata() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Preserve-only body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Equal(0, result.ImportReport.UnsupportedFeatureCount);
            Assert.Equal(2, result.CompoundFeatures.Count);
            Assert.Equal(2, result.ImportReport.CompoundFeatureCount);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.VbaProject]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.OleObject]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-macros-present"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-ole-objects-present"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByDetail["VbaProject|doc-macros-present|Compound:VbaProjectStorage"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByDetail["OleObject|doc-ole-objects-present|Compound:OleObjectStorage"]);
            Assert.Contains(result.CompoundFeatures, feature => feature.EntryPath == "_VBA_PROJECT_CUR");
            Assert.Contains(result.CompoundFeatures, feature => feature.EntryPath == "ObjectPool");
            Assert.Equal(2, result.Document.LegacyDocCompoundFeatures.Count);
            Assert.Empty(result.Document.LegacyDocUnsupportedFeatures);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved compound features | 2 |", markdown);
            Assert.Contains("| Unsupported features | 0 |", markdown);
            Assert.Contains("## Preserved Compound Features", markdown);
            Assert.DoesNotContain("## Unsupported Features", markdown);
            Assert.Contains("| VbaProject | doc-macros-present | Compound:VbaProjectStorage | _VBA_PROJECT_CUR |", markdown);
            Assert.Contains("| OleObject | doc-ole-objects-present | Compound:OleObjectStorage | ObjectPool |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_UsesRootDocumentStreamsWhenNestedStreamsHaveSameNames() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithNestedCollidingStreams("Root document body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Equal("Root document body", Assert.Single(result.Document.Paragraphs).Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsActiveXAndEmbeddedPackageStorageAsCompoundMetadata() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithActiveXAndEmbeddedPackageStorage("ActiveX body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Equal(3, result.CompoundFeatures.Count);
            Assert.Equal(3, result.ImportReport.CompoundFeatureCount);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.OleObject]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.ActiveXControl]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.EmbeddedPackage]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-ole-objects-present"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-activex-controls-present"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-embedded-packages-present"]);
            Assert.Contains(result.CompoundFeatures, feature => feature.EntryPath == "ActiveX");
            Assert.Contains(result.CompoundFeatures, feature => feature.EntryPath == "ObjectPool");
            Assert.Contains(result.CompoundFeatures, feature => feature.EntryPath == "\u0001Ole10Native");
            Assert.Empty(result.Document.LegacyDocUnsupportedFeatures);
            Assert.Equal(3, result.Document.LegacyDocCompoundFeatures.Count);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved compound features | 3 |", markdown);
            Assert.Contains("| Unsupported features | 0 |", markdown);
            Assert.DoesNotContain("## Unsupported Features", markdown);
            Assert.Contains("| OleObject | doc-ole-objects-present | Compound:OleObjectStorage | ObjectPool |", markdown);
            Assert.Contains("| ActiveXControl | doc-activex-controls-present | Compound:ActiveXControlStorage | ActiveX |", markdown);
            Assert.Contains("| EmbeddedPackage | doc-embedded-packages-present | Compound:EmbeddedPackageStorage | \u0001Ole10Native |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsBinaryDataStreamAsCompoundMetadata() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithDataStream("Data body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            DocCompoundFeature feature = Assert.Single(result.CompoundFeatures);
            Assert.Equal(DocCompoundFeatureKind.BinaryData, feature.Kind);
            Assert.Equal("doc-binary-data-stream-present", feature.Code);
            Assert.Equal("Compound:BinaryDataStream", feature.DetailCode);
            Assert.Equal("Data", feature.EntryPath);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByKind[DocCompoundFeatureKind.BinaryData]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByCode["doc-binary-data-stream-present"]);
            Assert.Equal(1, result.ImportReport.CompoundFeaturesByDetail["BinaryData|doc-binary-data-stream-present|Compound:BinaryDataStream"]);
            Assert.Empty(result.Document.LegacyDocUnsupportedFeatures);
            DocCompoundFeature documentFeature = Assert.Single(result.Document.LegacyDocCompoundFeatures);
            Assert.Equal(DocCompoundFeatureKind.BinaryData, documentFeature.Kind);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved compound features | 1 |", markdown);
            Assert.Contains("| Unsupported features | 0 |", markdown);
            Assert.DoesNotContain("## Unsupported Features", markdown);
            Assert.Contains("| BinaryData | doc-binary-data-stream-present | Compound:BinaryDataStream | Data |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsFastSaveAsUnsupportedAndPictureAsPreservedMetadata() {
            const ushort flags = 0x0200 | 0x0004 | 0x0008;
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFibFlags(flags, "Fast-saved body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            DocUnsupportedFeature unsupportedFeature = Assert.Single(result.UnsupportedFeatures);
            Assert.Equal(DocUnsupportedFeatureKind.FastSave, unsupportedFeature.Kind);
            DocPreservedFeature preservedFeature = Assert.Single(result.PreservedFeatures);
            Assert.Equal(DocPreservedFeatureKind.Picture, preservedFeature.Kind);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.FastSave]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-fast-save-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByDetail["FastSave|doc-fast-save-present|Fib:FComplex"]);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByKind[DocPreservedFeatureKind.Picture]);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByCode["doc-pictures-present"]);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByDetail["Picture|doc-pictures-present|Fib:FHasPic"]);
            Assert.Single(result.Document.LegacyDocUnsupportedFeatures);
            Assert.Contains(result.Document.LegacyDocPreservedFeatures, feature => feature.Kind == DocPreservedFeatureKind.Picture);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved features | 1 |", markdown);
            Assert.Contains("| FastSave | doc-fast-save-present | Fib:FComplex |  |", markdown);
            Assert.Contains("| Picture | doc-pictures-present | Fib:FHasPic |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsQuickSaveCountFibFlagAsImportDiagnostic() {
            const ushort flags = 0x0200 | 0x0030;
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFibFlags(flags, "Quick-saved body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Empty(result.ImportReport.UnsupportedFeatures);
            Assert.Equal(0, result.ImportReport.UnsupportedFeatureCount);
            Assert.False(result.ImportReport.UnsupportedFeaturesByKind.ContainsKey(DocUnsupportedFeatureKind.FastSave));
            DocImportDiagnostic diagnostic = Assert.Single(result.NativeDiagnostics);
            Assert.Equal("doc-quick-save-history-present", diagnostic.Code);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Contains("3 quick-save revision", diagnostic.Message);
            Assert.Equal(1, result.ImportReport.DiagnosticsByCode["doc-quick-save-history-present"]);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.DoesNotContain("## Unsupported Features", markdown);
            Assert.Contains("| doc-quick-save-history-present | 1 |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsRevisionMarkingDopFlagIntoSettings() {
            const uint revisionMarkingFlag = 0x00008000;
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithRevisionTrackingDop(revisionMarkingFlag, "Tracked body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Tracked body", Assert.Single(result.Document.Paragraphs).Text);
            Assert.True(result.Document.Settings.TrackRevisions);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Empty(result.PreservedFeatures);
            Assert.Empty(result.Document.LegacyDocUnsupportedFeatures);
            Assert.Empty(result.Document.LegacyDocPreservedFeatures);
            Assert.False(result.ImportReport.PreservedFeaturesByKind.ContainsKey(DocPreservedFeatureKind.RevisionTracking));

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(result.Document.ToBytes()));
            Assert.True(reloaded.Settings.TrackRevisions);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved features | 0 |", markdown);
            Assert.Contains("| Unsupported features | 0 |", markdown);
            Assert.DoesNotContain("DOC-REVISION-TRACKING-PRESENT", markdown);
            Assert.DoesNotContain("## Unsupported Features", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsLockedRevisionTrackingDopFlagIntoProtectionSettings() {
            const uint revisionMarkingAndLockFlags = 0x40008000;
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithRevisionTrackingDop(revisionMarkingAndLockFlags, "Tracked body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Tracked body", Assert.Single(result.Document.Paragraphs).Text);
            Assert.True(result.Document.Settings.TrackRevisions);
            Assert.Empty(result.UnsupportedFeatures);
            Assert.Empty(result.PreservedFeatures);
            Assert.Empty(result.Document.LegacyDocUnsupportedFeatures);
            Assert.Empty(result.Document.LegacyDocPreservedFeatures);
            Assert.Equal(WordDocumentProtectionType.TrackedChanges, result.Document.Settings.ProtectionType);

            byte[] savedBytes = result.Document.ToBytes();
            using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(savedBytes), false);
            DocumentProtection protection = Assert.Single(package.MainDocumentPart!.DocumentSettingsPart!.Settings!.Elements<DocumentProtection>());
            Assert.Equal(DocumentProtectionValues.TrackedChanges, protection.Edit!.Value);
            Assert.True(protection.Enforcement!.Value);

            using WordDocument reloaded = WordDocument.Load(new MemoryStream(savedBytes));
            Assert.True(reloaded.Settings.TrackRevisions);
            Assert.Equal(WordDocumentProtectionType.TrackedChanges, reloaded.Settings.ProtectionType);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved features | 0 |", markdown);
            Assert.Contains("| Unsupported features | 0 |", markdown);
            Assert.DoesNotContain("DOC-LOCKED-REVISION-TRACKING-PRESENT", markdown);
            Assert.DoesNotContain("## Unsupported Features", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsUnsupportedStoryCounts() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedStoryCounts("Body story");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Body story", Assert.Single(result.Document.Paragraphs).Text);
            Assert.Equal(6, result.UnsupportedFeatures.Count);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.HeaderFooter]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.Footnote]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.Endnote]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.Comment]);
            Assert.Equal(2, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.TextBox]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-header-footer-stories-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-footnote-stories-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-endnote-stories-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-comment-stories-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-textbox-stories-present"]);
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-header-textbox-stories-present"]);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Unsupported features | 6 |", markdown);
            Assert.Contains("| HeaderFooter | doc-header-footer-stories-present | Fib:CcpHdd |  |", markdown);
            Assert.Contains("| Footnote | doc-footnote-stories-present | Fib:CcpFtn |  |", markdown);
            Assert.Contains("| Endnote | doc-endnote-stories-present | Fib:CcpEdn |  |", markdown);
            Assert.Contains("| Comment | doc-comment-stories-present | Fib:CcpAtn |  |", markdown);
            Assert.Contains("| TextBox | doc-textbox-stories-present | Fib:CcpTxbx |  |", markdown);
            Assert.Contains("| TextBox | doc-header-textbox-stories-present | Fib:CcpHdrTxbx |  |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsUnprojectedBookmarksAsPreservedMetadata() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedStoryBookmark("Body story");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Body story", Assert.Single(result.Document.Paragraphs).Text);
            Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Bookmark);
            DocPreservedFeature feature = Assert.Single(result.PreservedFeatures);
            Assert.Equal(DocPreservedFeatureKind.Bookmark, feature.Kind);
            Assert.Equal("doc-bookmark-range-present", feature.Code);
            Assert.Equal("Fib:PlcfBkf", feature.DetailCode);
            Assert.Contains("UnprojectedStoryBookmark", feature.Description);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByKind[DocPreservedFeatureKind.Bookmark]);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByCode["doc-bookmark-range-present"]);
            Assert.Equal(1, result.ImportReport.PreservedFeaturesByDetail["Bookmark|doc-bookmark-range-present|Fib:PlcfBkf"]);
            Assert.Contains(result.Document.LegacyDocPreservedFeatures, item => item.Kind == DocPreservedFeatureKind.Bookmark);

            string markdown = result.ImportReport.ToMarkdown();
            Assert.Contains("| Preserved features | 1 |", markdown);
            Assert.Contains("| Unsupported features | 6 |", markdown);
            Assert.Contains("| Bookmark | doc-bookmark-range-present | Fib:PlcfBkf |", markdown);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsReadableTextBoxStories() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithReadableTextBoxStories(
                bodyText: "Body story",
                bodyTextBoxText: "Body text box",
                headerTextBoxText: "Header text box");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Body story", Assert.Single(result.Document.Paragraphs, paragraph => paragraph.Text == "Body story").Text);
            DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures, item => item.Kind == DocUnsupportedFeatureKind.TextBox);
            Assert.Equal("doc-header-textbox-stories-present", feature.Code);
            Assert.False(result.ImportReport.UnsupportedFeaturesByCode.ContainsKey("doc-textbox-stories-present"));
            Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-header-textbox-stories-present"]);

            WordTextBox[] textBoxes = result.Document.TextBoxes.ToArray();
            WordTextBox textBox = Assert.Single(textBoxes);
            Assert.Contains(textBox.Paragraphs, paragraph => paragraph.Text.Contains("Body text box", StringComparison.Ordinal));
            Assert.DoesNotContain(textBoxes, item => item.Paragraphs.Any(paragraph => paragraph.Text.Contains("Header text box", StringComparison.Ordinal)));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_SkipsLongEmptyTextBoxStories() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithReadableTextBoxStories(
                bodyText: "Body story",
                bodyTextBoxText: new string('\r', 4096),
                headerTextBoxText: new string('\r', 4096));

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.Empty(result.Document.TextBoxes);
            Assert.Contains(result.Document.Paragraphs, paragraph => paragraph.Text == "Body story");
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsReadableTextBoxStoryBookmarks() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithReadableTextBoxStoryBookmark(
                bodyText: "Body story",
                bodyTextBoxText: "Body text box",
                bookmarkName: "TextBoxBookmark");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.DoesNotContain(result.PreservedFeatures, feature => feature.Kind == DocPreservedFeatureKind.Bookmark);
                Assert.DoesNotContain(result.ImportReport.PreservedFeaturesByKind, entry => entry.Key == DocPreservedFeatureKind.Bookmark);

                result.Document.Save(docxPath);
                using WordprocessingDocument package = WordprocessingDocument.Open(docxPath, false);
                TextBoxContent textBoxContent = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>());
                BookmarkStart bookmarkStart = Assert.Single(textBoxContent.Descendants<BookmarkStart>());
                BookmarkEnd bookmarkEnd = Assert.Single(textBoxContent.Descendants<BookmarkEnd>());
                Assert.Equal("TextBoxBookmark", bookmarkStart.Name!.Value);
                Assert.Equal(bookmarkStart.Id!.Value, bookmarkEnd.Id!.Value);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFormattedTextBoxStoryRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFormattedTextBoxStory("Body with formatted text box");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.TextBox);

                Assert.Single(result.Document.TextBoxes);

                result.Document.Save(docxPath);
                AssertFormattedTextBoxRuns(docxPath);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleCommentStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithCommentStory("Body with comment", "Projected comment");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with comment", result.Document.Sections[0].Paragraphs[0].Text);
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Comment);

                WordComment comment = Assert.Single(result.Document.Comments);
                Assert.Equal("Projected comment", comment.Text);
                Assert.Equal("LD", comment.Initials);
                Assert.Equal("Legacy DOC", comment.Author);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordComment reloadedComment = Assert.Single(reloaded.Comments);
                Assert.Equal("Projected comment", reloadedComment.Text);
                Assert.Equal("LD", reloadedComment.Initials);
                Assert.Equal("Legacy DOC", reloadedComment.Author);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsLeadingCommentStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithLeadingCommentStory("Body with leading comment", "Leading comment");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Contains(result.Document.Sections[0].Paragraphs, paragraph => paragraph.Text == "Body with leading comment");
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Comment);

                WordComment comment = Assert.Single(result.Document.Comments);
                Assert.Equal("Leading comment", comment.Text);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordComment reloadedComment = Assert.Single(reloaded.Comments);
                Assert.Equal("Leading comment", reloadedComment.Text);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFormattedCommentStoryRuns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFormattedCommentStory("Body with formatted comment");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with formatted comment", result.Document.Sections[0].Paragraphs[0].Text);
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Comment);

                WordComment comment = Assert.Single(result.Document.Comments);
                Assert.Equal("plain bold italic", comment.Text);

                result.Document.Save(docxPath);
                AssertFormattedCommentRuns(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordComment reloadedComment = Assert.Single(reloaded.Comments);
                Assert.Equal("plain bold italic", reloadedComment.Text);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleFootnoteStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFootnoteStory("Body with note", "Projected footnote");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with note", result.Document.Sections[0].Paragraphs[0].Text);
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Footnote);

                WordFootNote footnote = Assert.Single(result.Document.FootNotes);
                Assert.Equal("Projected footnote", footnote.Paragraphs![1].Text);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordFootNote reloadedFootnote = Assert.Single(reloaded.FootNotes);
                Assert.Equal("Projected footnote", reloadedFootnote.Paragraphs![1].Text);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Theory]
        [InlineData(false, "doc-footnote-plc-invalid")]
        [InlineData(true, "doc-endnote-plc-invalid")]
        public void LegacyDoc_LoadLegacyDocWithReport_ClassifiesUnreadNotesAsOmissions(bool endnote, string code) {
            byte[] docBytes = endnote
                ? LegacyDocTestBuilder.CreateSimpleDocWithEndnoteStory("Body with note", "Lost endnote", omitReferencePlc: true)
                : LegacyDocTestBuilder.CreateSimpleDocWithFootnoteStory("Body with note", "Lost footnote", omitReferencePlc: true);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(
                new MemoryStream(docBytes), new LegacyDocImportOptions { ReportUnsupportedContent = false });
            Assert.True(result.HasDocument);
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == code);
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == code && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(result.Summary.Diagnostics, diagnostic =>
                diagnostic.Code == code && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Empty(endnote ? result.Document.EndNotes : result.Document.FootNotes);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
            Assert.ThrowsAny<OfficeConversionException>(() => result.Summary.ThrowIfLoss());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ClassifiesUnreadCommentsAsOmissions() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithCommentStory(
                "Body with comment", "Lost comment", omitReferencePlc: true);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(
                new MemoryStream(docBytes), new LegacyDocImportOptions { ReportUnsupportedContent = false });
            Assert.True(result.HasDocument);
            Assert.Empty(result.LegacyDocument.Comments);
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == "doc-comment-plc-invalid" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void LegacyDoc_LoadLegacyDocWithReport_ClassifiesUnreadOlePropertiesAsOmission(bool documentSummary, bool emptyStream) {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnreadableProperties("Retained text", documentSummary, emptyStream);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(
                new MemoryStream(docBytes), new LegacyDocImportOptions { ReportUnsupportedContent = false });
            Assert.True(result.HasDocument);
            Assert.Equal("Retained text", result.Document.Sections[0].Paragraphs[0].Text);
            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == "doc-ole-properties-unreadable"
                && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFormattedFootnoteStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFormattedFootnoteStory("Body with formatted note");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with formatted note", result.Document.Sections[0].Paragraphs[0].Text);

                WordFootNote footnote = Assert.Single(result.Document.FootNotes);
                AssertFormattedNoteRuns(footnote.Paragraphs!);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordFootNote reloadedFootnote = Assert.Single(reloaded.FootNotes);
                AssertFormattedNoteRuns(reloadedFootnote.Paragraphs!);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleEndnoteStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithEndnoteStory("Body with endnote", "Projected endnote");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with endnote", result.Document.Sections[0].Paragraphs[0].Text);
                Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.Endnote);

                WordEndNote endnote = Assert.Single(result.Document.EndNotes);
                Assert.Equal("Projected endnote", endnote.Paragraphs![1].Text);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordEndNote reloadedEndnote = Assert.Single(reloaded.EndNotes);
                Assert.Equal("Projected endnote", reloadedEndnote.Paragraphs![1].Text);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFormattedEndnoteStory() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFormattedEndnoteStory("Body with formatted endnote");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.True(result.HasDocument);
                Assert.Equal("Body with formatted endnote", result.Document.Sections[0].Paragraphs[0].Text);

                WordEndNote endnote = Assert.Single(result.Document.EndNotes);
                AssertFormattedNoteRuns(endnote.Paragraphs!);

                result.Document.Save(docxPath);

                using WordDocument reloaded = WordDocument.Load(docxPath);
                WordEndNote reloadedEndnote = Assert.Single(reloaded.EndNotes);
                AssertFormattedNoteRuns(reloadedEndnote.Paragraphs!);
            } finally {
                DeleteIfExists(docxPath);
            }
        }

        private static void AssertFormattedNoteRuns(IReadOnlyList<WordParagraph> paragraphs, string expectedPrefix = "") {
            WordParagraph[] runs = paragraphs.Where(paragraph => paragraph.Text.Length > 0).ToArray();
            Assert.Equal(3, runs.Length);
            Assert.Equal(expectedPrefix + "plain ", runs[0].Text);
            Assert.False(runs[0].Bold);
            Assert.False(runs[0].Italic);
            Assert.Equal("bold ", runs[1].Text);
            Assert.True(runs[1].Bold);
            Assert.NotNull(runs[1].RunXml()?.RunProperties?.BoldComplexScript);
            Assert.False(runs[1].Italic);
            Assert.Equal("italic", runs[2].Text);
            Assert.False(runs[2].Bold);
            Assert.True(runs[2].Italic);
            Assert.NotNull(runs[2].RunXml()?.RunProperties?.ItalicComplexScript);
        }

        private static void AssertFormattedCommentRuns(string docxPath) {
            using WordprocessingDocument package = WordprocessingDocument.Open(docxPath, false);
            Comment comment = Assert.Single(package.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>());
            Paragraph paragraph = Assert.Single(comment.Elements<Paragraph>());
            Run[] runs = paragraph.Elements<Run>()
                .Where(run => !string.IsNullOrEmpty(run.InnerText))
                .ToArray();
            Assert.Equal(3, runs.Length);
            Assert.Equal("plain ", runs[0].InnerText);
            Assert.Null(runs[0].RunProperties?.GetFirstChild<Bold>());
            Assert.Null(runs[0].RunProperties?.GetFirstChild<Italic>());
            Assert.Equal("bold ", runs[1].InnerText);
            Assert.NotNull(runs[1].RunProperties?.GetFirstChild<Bold>());
            Assert.NotNull(runs[1].RunProperties?.GetFirstChild<BoldComplexScript>());
            Assert.Null(runs[1].RunProperties?.GetFirstChild<Italic>());
            Assert.Equal("italic", runs[2].InnerText);
            Assert.Null(runs[2].RunProperties?.GetFirstChild<Bold>());
            Assert.NotNull(runs[2].RunProperties?.GetFirstChild<Italic>());
            Assert.NotNull(runs[2].RunProperties?.GetFirstChild<ItalicComplexScript>());
        }

        private static void AssertFormattedTextBoxRuns(string docxPath) {
            using WordprocessingDocument package = WordprocessingDocument.Open(docxPath, false);
            TextBoxContent textBoxContent = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<TextBoxContent>());
            Paragraph paragraph = Assert.Single(textBoxContent.Elements<Paragraph>());
            Run[] runs = paragraph.Elements<Run>()
                .Where(run => !string.IsNullOrEmpty(run.InnerText))
                .ToArray();
            Assert.Equal(3, runs.Length);
            Assert.Equal("plain ", runs[0].InnerText);
            Assert.Null(runs[0].RunProperties?.GetFirstChild<Bold>());
            Assert.Null(runs[0].RunProperties?.GetFirstChild<Italic>());
            Assert.Equal("bold ", runs[1].InnerText);
            Assert.NotNull(runs[1].RunProperties?.GetFirstChild<Bold>());
            Assert.NotNull(runs[1].RunProperties?.GetFirstChild<BoldComplexScript>());
            Assert.Null(runs[1].RunProperties?.GetFirstChild<Italic>());
            Assert.Equal("italic", runs[2].InnerText);
            Assert.Null(runs[2].RunProperties?.GetFirstChild<Bold>());
            Assert.NotNull(runs[2].RunProperties?.GetFirstChild<Italic>());
            Assert.NotNull(runs[2].RunProperties?.GetFirstChild<ItalicComplexScript>());
        }

        private static void AssertNotePageFields(IReadOnlyList<WordParagraph> paragraphs, string expectedPrefix) {
            Assert.Contains(paragraphs, paragraph => paragraph.Text == expectedPrefix);
            Assert.Contains(paragraphs, paragraph => paragraph.Text == " of ");
            Assert.Contains(paragraphs, paragraph => paragraph.Text == " done");
            SimpleField pageField = Assert.Single(DistinctParagraphNodes(paragraphs)
                .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>()).Distinct(),
                field => IsFieldInstruction(field, "PAGE"));
            Assert.Equal("[Document Page]", pageField.InnerText);
            Assert.Contains(paragraphs, paragraph => HasCachedPageField(paragraph));
            SimpleField totalPagesField = Assert.Single(
                DistinctParagraphNodes(paragraphs)
                    .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>())
                    .Distinct(),
                field => field.Instruction?.Value?.Contains("NUMPAGES", StringComparison.OrdinalIgnoreCase) == true);
            Assert.Equal("[Document NumPages]", totalPagesField.InnerText);
            foreach (WordParagraph paragraph in paragraphs) {
                Assert.DoesNotContain("PAGE", paragraph.Xml().InnerText, StringComparison.Ordinal);
                Assert.DoesNotContain("NUMPAGES", paragraph.Xml().InnerText, StringComparison.Ordinal);
                Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.End);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsInternalBookmarkHyperlinkFields() {
            string fieldText = LegacyDocField.Begin
                + " HYPERLINK \\l \"TargetBookmark\" "
                + LegacyDocField.Separator
                + "inside"
                + LegacyDocField.End;
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Jump " + fieldText + " now", "Target");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Empty(result.UnsupportedFeatures);
            string visibleText = string.Concat(result.Document.Paragraphs[0].GetRuns().Select(run => GetNoteRunText(run)));
            Assert.Equal("Jump inside now", visibleText);
            Assert.DoesNotContain("HYPERLINK", visibleText, StringComparison.Ordinal);
            Assert.DoesNotContain(visibleText, character => character == LegacyDocField.Begin);
            Assert.DoesNotContain(visibleText, character => character == LegacyDocField.Separator);
            Assert.DoesNotContain(visibleText, character => character == LegacyDocField.End);

            WordHyperlink hyperlink = Assert.Single(result.Document.Hyperlinks);
            Assert.Equal("inside", hyperlink.Text);
            Assert.Equal("TargetBookmark", hyperlink.Anchor);
            Assert.Null(hyperlink.Uri);
        }

        private static string GetNoteRunText(WordParagraph run) {
            return run.IsHyperlink
                ? GetHyperlinkDisplayText(ReadHyperlinkXml(run.Hyperlink!))
                : run.Text;
        }

        private static string GetHyperlinkDisplayText(Hyperlink hyperlink) {
            var builder = new StringBuilder();
            foreach (Run run in hyperlink.Elements<Run>()) {
                foreach (OpenXmlElement child in run.ChildElements) {
                    switch (child) {
                        case Text text:
                            builder.Append(text.Text);
                            break;
                        case TabChar:
                            builder.Append('\t');
                            break;
                        case Break breakNode:
                            builder.Append(breakNode.Type?.Value == BreakValues.Page
                                ? LegacyDocSpecialCharacters.PageBreak
                                : breakNode.Type?.Value == BreakValues.Column
                                    ? LegacyDocSpecialCharacters.ColumnBreak
                                    : LegacyDocSpecialCharacters.TextWrappingBreak);
                            break;
                    }
                }
            }

            return builder.ToString();
        }

        private static string GetHyperlinkText(Hyperlink hyperlink) {
            return string.Concat(hyperlink.Descendants<Text>().Select(text => text.Text));
        }

        private static Run CreateTextRun(string value) {
            return new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
        }

        private static SdtRun CreateInlineContentControl(string alias, params OpenXmlElement[] children) {
            return new SdtRun(
                new SdtProperties(new SdtAlias { Val = alias }),
                new SdtContentRun(children));
        }

        private static void AddCustomParagraphStyle(Styles styles, string styleId, string styleName, StyleRunProperties runProperties) {
            var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
            style.Append(new StyleName { Val = styleName });
            style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
            style.Append(runProperties);
            styles.Append(style);
        }

        private static StyleRunProperties AssertCustomStyleRunProperties(Styles styles, string styleId) {
            Style style = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == styleId);
            return Assert.IsType<StyleRunProperties>(style.StyleRunProperties);
        }

        private static void AddProofErrorBoundary(Hyperlink hyperlink) {
            hyperlink.PrependChild(new ProofError { Type = ProofingErrorValues.SpellStart });
            hyperlink.Append(new ProofError { Type = ProofingErrorValues.SpellEnd });
        }

        private static void AddProofErrorAroundComplexFieldResults(Paragraph paragraph) {
            foreach (Run run in paragraph.Elements<Run>().Where(run => HasFieldChar(run, FieldCharValues.Separate)).ToArray()) {
                run.InsertAfterSelf(new ProofError { Type = ProofingErrorValues.SpellStart });
            }

            foreach (Run run in paragraph.Elements<Run>().Where(run => HasFieldChar(run, FieldCharValues.End)).ToArray()) {
                run.InsertBeforeSelf(new ProofError { Type = ProofingErrorValues.SpellEnd });
            }
        }

        private static bool HasFieldChar(Run run, FieldCharValues fieldCharType) {
            return run.Elements<FieldChar>().Any(fieldChar => fieldChar.FieldCharType?.Value == fieldCharType);
        }

        private static void AddCommentMarkers(WordParagraph paragraph, string id) {
            paragraph.Edit(p => {
                p.Append(
                    new CommentRangeStart { Id = id },
                    new Run(new Text("commented")),
                    new CommentRangeEnd { Id = id },
                    new Run(new CommentReference { Id = id }));
            });
        }

        private static void ReplaceHyperlinkDisplayWithInlineContentControl(Hyperlink hyperlink, string alias, string first, string nested, string second) {
            foreach (OpenXmlElement child in hyperlink.ChildElements.ToArray()) {
                child.Remove();
            }

            hyperlink.Append(CreateInlineContentControl(
                alias,
                CreateTextRun(first),
                CreateInlineContentControl(alias + " nested", CreateTextRun(nested)),
                CreateTextRun(second)));
        }

        private static void AssertNoteBookmarkContent(WordParagraph paragraph, string bookmarkName, string expectedText, string expectedPrefix = "") {
            OpenXmlElement[] content = paragraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();
            int contentStart = AssertExpectedNotePrefix(content, expectedPrefix);
            Assert.Equal(contentStart + 3, content.Length);
            BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[contentStart]);
            Assert.Equal(bookmarkName, bookmarkStart.Name?.Value);
            Assert.Equal(expectedText, Assert.IsType<Text>(Assert.IsType<Run>(content[contentStart + 1]).FirstChild).Text);
            BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[contentStart + 2]);
            Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
        }

        private static void AssertCrossParagraphBookmarkContent(WordParagraph firstParagraph, WordParagraph secondParagraph, string bookmarkName, string firstText, string secondText, string expectedPrefix = "") {
            OpenXmlElement[] firstContent = firstParagraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();
            OpenXmlElement[] secondContent = secondParagraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();
            int contentStart = AssertExpectedNotePrefix(firstContent, expectedPrefix);
            Assert.Equal(contentStart + 2, firstContent.Length);
            Assert.Equal(2, secondContent.Length);
            BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(firstContent[contentStart]);
            Assert.Equal(bookmarkName, bookmarkStart.Name?.Value);
            Assert.Equal(firstText, Assert.IsType<Text>(Assert.IsType<Run>(firstContent[contentStart + 1]).FirstChild).Text);
            Assert.Equal(secondText, Assert.IsType<Text>(Assert.IsType<Run>(secondContent[0]).FirstChild).Text);
            BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(secondContent[1]);
            Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            Assert.DoesNotContain(firstContent, element => element is BookmarkEnd);
            Assert.DoesNotContain(secondContent, element => element is BookmarkStart);
        }

        private static void AssertParagraphBoundaryBookmarkContent(WordParagraph firstParagraph, WordParagraph secondParagraph, string bookmarkName, string firstText, string secondText, string expectedPrefix = "") {
            OpenXmlElement[] firstContent = firstParagraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();
            OpenXmlElement[] secondContent = secondParagraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();
            int contentStart = AssertExpectedNotePrefix(firstContent, expectedPrefix);
            Assert.Equal(contentStart + 2, firstContent.Length);
            Assert.Equal(2, secondContent.Length);
            BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(firstContent[contentStart]);
            Assert.Equal(bookmarkName, bookmarkStart.Name?.Value);
            Assert.Equal(firstText, Assert.IsType<Text>(Assert.IsType<Run>(firstContent[contentStart + 1]).FirstChild).Text);
            BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(secondContent[0]);
            Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            Assert.Equal(secondText, Assert.IsType<Text>(Assert.IsType<Run>(secondContent[1]).FirstChild).Text);
            Assert.DoesNotContain(firstContent, element => element is BookmarkEnd);
            Assert.DoesNotContain(secondContent, element => element is BookmarkStart);
        }

        private static void AssertZeroLengthBookmarkContent(WordParagraph paragraph, string bookmarkName) {
            OpenXmlElement[] content = paragraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();

            Assert.Equal(2, content.Length);
            BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[0]);
            Assert.Equal(bookmarkName, bookmarkStart.Name?.Value);
            BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[1]);
            Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
        }

        private static void AssertLeadingZeroLengthBookmarkContent(WordParagraph paragraph, string bookmarkName, string expectedText, string expectedPrefix = "") {
            OpenXmlElement[] content = paragraph.Xml().ChildElements
                .Where(element => element is not ParagraphProperties && !ContainsNoteReferenceMark(element))
                .ToArray();

            int contentStart = AssertExpectedNotePrefix(content, expectedPrefix);
            Assert.Equal(contentStart + 3, content.Length);
            BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[contentStart]);
            Assert.Equal(bookmarkName, bookmarkStart.Name?.Value);
            BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[contentStart + 1]);
            Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            Assert.Equal(expectedText, Assert.IsType<Text>(Assert.IsType<Run>(content[contentStart + 2]).FirstChild).Text);
        }

        private static int AssertExpectedNotePrefix(OpenXmlElement[] content, string expectedPrefix) {
            if (expectedPrefix.Length == 0) return 0;
            Run prefixRun = Assert.IsType<Run>(content[0]);
            Assert.Equal(expectedPrefix, Assert.Single(prefixRun.Elements<Text>()).Text);
            Assert.Single(prefixRun.ChildElements, element => element is not RunProperties);
            return 1;
        }

        private static WordParagraph AssertSingleParagraphWithBookmarkStart(IEnumerable<WordParagraph> paragraphs, string bookmarkName) {
            return Assert.Single(
                DistinctParagraphNodes(paragraphs),
                paragraph => paragraph.Xml().ChildElements.OfType<BookmarkStart>().Any(bookmark => bookmark.Name?.Value == bookmarkName));
        }

        private static WordParagraph AssertSingleParagraphWithBookmarkEnd(IEnumerable<WordParagraph> paragraphs, string bookmarkId) {
            return Assert.Single(
                DistinctParagraphNodes(paragraphs),
                paragraph => paragraph.Xml().ChildElements.OfType<BookmarkEnd>().Any(bookmark => bookmark.Id?.Value == bookmarkId));
        }

        private static string AssertBookmarkStartId(WordParagraph paragraph, string bookmarkName) {
            BookmarkStart bookmarkStart = Assert.Single(
                paragraph.Xml().ChildElements.OfType<BookmarkStart>(),
                bookmark => bookmark.Name?.Value == bookmarkName);
            Assert.False(string.IsNullOrWhiteSpace(bookmarkStart.Id?.Value));
            return bookmarkStart.Id!.Value!;
        }

        private static IEnumerable<WordParagraph> DistinctParagraphNodes(IEnumerable<WordParagraph> paragraphs) {
            var seen = new HashSet<OfficeIMO.OpenXml.Internal.OfficeXmlNode>();
            foreach (WordParagraph paragraph in paragraphs) {
                if (seen.Add(paragraph.ParagraphNode)) {
                    yield return paragraph;
                }
            }
        }

        private static IEnumerable<WordHyperlink> DistinctHyperlinks(IEnumerable<WordHyperlink?> hyperlinks) {
            var seen = new HashSet<OfficeIMO.OpenXml.Internal.OfficeXmlNode>();
            foreach (WordHyperlink? hyperlink in hyperlinks) {
                if (hyperlink != null && seen.Add(hyperlink.ElementNode)) {
                    yield return hyperlink;
                }
            }
        }

        private static bool ContainsNoteReferenceMark(OpenXmlElement element) {
            return element.Descendants<FootnoteReferenceMark>().Any()
                || element.Descendants<EndnoteReferenceMark>().Any();
        }

        private static void AssertFormattedHeaderFooterRuns(IReadOnlyList<WordParagraph> paragraphs) {
            WordParagraph[] runs = paragraphs.Where(paragraph => paragraph.Text.Length > 0).ToArray();
            Assert.Equal(3, runs.Length);
            Assert.Equal("plain ", runs[0].Text);
            Assert.False(runs[0].Bold);
            Assert.False(runs[0].Italic);
            Assert.Equal("bold ", runs[1].Text);
            Assert.True(runs[1].Bold);
            Assert.NotNull(runs[1].RunXml()?.RunProperties?.BoldComplexScript);
            Assert.False(runs[1].Italic);
            Assert.Equal("italic", runs[2].Text);
            Assert.False(runs[2].Bold);
            Assert.True(runs[2].Italic);
            Assert.NotNull(runs[2].RunXml()?.RunProperties?.ItalicComplexScript);
        }

        private static void AssertHeaderFooterTabsAndBreaks(IReadOnlyList<WordParagraph> paragraphs) {
            Assert.NotEmpty(paragraphs);
            Paragraph paragraph = paragraphs[0].Xml();
            Assert.Single(paragraph.Descendants<TabChar>());
            Break[] breaks = paragraph.Descendants<Break>().ToArray();
            Assert.Equal(4, breaks.Length);
            Assert.Null(breaks[0].Type);
            Assert.Null(breaks[1].Type);
            Assert.Equal(BreakValues.Column, breaks[2].Type!.Value);
            Assert.Equal(BreakValues.Page, breaks[3].Type!.Value);
            Assert.DoesNotContain(paragraph.Descendants<Text>(), text => text.Text.Contains('\t') || text.Text.Contains('\v') || text.Text.Contains('\u000E') || text.Text.Contains('\f'));
            Assert.Equal(new[] { "Left", "Right", "Next", "Return", "Column", "Page" }, paragraph.Descendants<Text>().Select(text => text.Text).ToArray());
        }

        private static void AssertNoteTextWrappingBreak(WordParagraph paragraph, params string[] expectedText) {
            Break breakRun = Assert.Single(paragraph.Xml().Descendants<Break>());
            Assert.Null(breakRun.Type);
            Assert.DoesNotContain(paragraph.Xml().Descendants<Text>(), text => text.Text.Contains('\v'));
            Assert.Equal(expectedText, paragraph.Xml().Descendants<Text>().Select(text => text.Text).ToArray());
        }

        private static void AssertNoteTextWrappingAndColumnBreaks(WordParagraph paragraph, params string[] expectedText) {
            Break[] breaks = paragraph.Xml().Descendants<Break>().ToArray();
            Assert.Equal(2, breaks.Length);
            Assert.Null(breaks[0].Type);
            Assert.Equal(BreakValues.Column, breaks[1].Type!.Value);
            Assert.DoesNotContain(paragraph.Xml().Descendants<Text>(), text => text.Text.Contains('\v') || text.Text.Contains('\u000E'));
            Assert.Equal(expectedText, paragraph.Xml().Descendants<Text>().Select(text => text.Text).ToArray());
        }

        private static void AssertNoteTextWrappingCarriageReturnAndColumnBreaks(WordParagraph paragraph, params string[] expectedText) {
            Break[] breaks = paragraph.Xml().Descendants<Break>().ToArray();
            Assert.Equal(3, breaks.Length);
            Assert.Null(breaks[0].Type);
            Assert.Null(breaks[1].Type);
            Assert.Equal(BreakValues.Column, breaks[2].Type!.Value);
            Assert.DoesNotContain(paragraph.Xml().Descendants<Text>(), text => text.Text.Contains('\v') || text.Text.Contains('\u000E'));
            Assert.Equal(expectedText, paragraph.Xml().Descendants<Text>().Select(text => text.Text).ToArray());
        }

        private static void AssertNotePageBreak(WordParagraph paragraph, params string[] expectedText) {
            Break breakRun = Assert.Single(paragraph.Xml().Descendants<Break>());
            Assert.Equal(BreakValues.Page, breakRun.Type!.Value);
            Assert.DoesNotContain(paragraph.Xml().Descendants<Text>(), text => text.Text.Contains('\f'));
            Assert.Equal(expectedText, paragraph.Xml().Descendants<Text>().Select(text => text.Text).ToArray());
        }

        private static void AssertHeaderFooterParagraphFormatting(WordParagraph paragraph, WordParagraphAlignment expectedAlignment) {
            Assert.Equal(expectedAlignment, paragraph.Alignment);
            Assert.Equal(240, checked((int?)(paragraph.LineSpacingBefore?.ToTwips())));
            Assert.Equal(120, checked((int?)(paragraph.LineSpacingAfter?.ToTwips())));
            Assert.Equal(360, paragraph.NativeLineSpacingValue);
            Assert.Equal(720, checked((int?)(paragraph.IndentationBefore?.ToTwips())));
            Assert.Equal(360, checked((int?)(paragraph.IndentationAfter?.ToTwips())));
            Assert.Equal(240, checked((int?)(paragraph.IndentationFirstLine?.ToTwips())));
        }

        private static void ApplyNoteParagraphFormatting(WordParagraph paragraph, WordParagraphAlignment alignment) {
            paragraph.Alignment = alignment;
            paragraph.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
            paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
            paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1.5);
            paragraph.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
            paragraph.IndentationAfter = global::OfficeIMO.OfficeLength.Points(18D);
            paragraph.IndentationFirstLine = global::OfficeIMO.OfficeLength.Points(12D);
        }

        private static void AssertNoteParagraphFormatting(IReadOnlyList<WordParagraph> paragraphs, string expectedText, WordParagraphAlignment expectedAlignment) {
            WordParagraph paragraph = Assert.Single(paragraphs, noteParagraph => noteParagraph.Text == expectedText);
            AssertHeaderFooterParagraphFormatting(paragraph, expectedAlignment);
        }


        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_DoesNotProjectUnsupportedStoryTextIntoBody() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedHeaderFooterStoryText("Body story", "Header leak");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Body story", Assert.Single(result.Document.Paragraphs).Text);
            Assert.DoesNotContain(result.Document.Paragraphs, paragraph => paragraph.Text.Contains("Header leak", StringComparison.Ordinal));
            DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures);
            Assert.Equal(DocUnsupportedFeatureKind.HeaderFooter, feature.Kind);
            Assert.Equal("doc-header-footer-stories-present", feature.Code);
            Assert.Equal("Fib:CcpHdd", feature.DetailCode);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSimpleHeaderFooterStories() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithHeaderFooterStories(
                "Body story",
                defaultHeader: "Projected header",
                defaultFooter: "Projected footer");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.True(result.HasDocument);
            Assert.Equal("Body story", Assert.Single(result.Document.Paragraphs).Text);
            Assert.DoesNotContain(result.UnsupportedFeatures, feature => feature.Kind == DocUnsupportedFeatureKind.HeaderFooter);

            WordSection section = Assert.Single(result.Document.Sections);
            Assert.NotNull(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
            Assert.NotNull(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
            WordHeader defaultHeader = section.PageSetup.Header;
            WordFooter defaultFooter = section.PageSetup.Footer;
            Assert.Equal("Projected header", Assert.Single(defaultHeader.Paragraphs).Text);
            Assert.Equal("Projected footer", Assert.Single(defaultFooter.Paragraphs).Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsMultipleSectionsAndBlocksNativeDocResave() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithMultipleSectionDescriptors("Section one");
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures);
                Assert.Equal(DocUnsupportedFeatureKind.Section, feature.Kind);
                Assert.Equal("doc-multiple-sections-present", feature.Code);
                Assert.Equal("Fib:PlcfSed", feature.DetailCode);
                Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByKind[DocUnsupportedFeatureKind.Section]);
                Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByCode["doc-multiple-sections-present"]);
                Assert.Equal(1, result.ImportReport.UnsupportedFeaturesByDetail["Section|doc-multiple-sections-present|Fib:PlcfSed"]);
                Assert.Contains("| Section | doc-multiple-sections-present | Fib:PlcfSed |  |", result.ImportReport.ToMarkdown());

                using WordDocument document = WordDocument.Load(new MemoryStream(docBytes));

                Assert.Contains(document.LegacyDocUnsupportedFeatures, item => item.Kind == DocUnsupportedFeatureKind.Section);
                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));
                Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "doc-multiple-sections-present");
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ReportsSectionBoundaryInsideTableCell() {
            byte[] docBytes = LegacyDocTestBuilder.CreateUnicodeDocWithSectionBoundaryInsideTableCell();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                DocUnsupportedFeature feature = Assert.Single(result.UnsupportedFeatures);
                Assert.Equal(DocUnsupportedFeatureKind.Section, feature.Kind);
                Assert.Equal("doc-multiple-sections-present", feature.Code);
                Assert.Equal("Fib:PlcfSed", feature.DetailCode);
                Assert.Contains("does not align with a supported body-block boundary", feature.Description);

                Assert.True(result.HasDocument);
                Assert.Single(result.Document.Sections);
                WordTable table = Assert.Single(result.Document.Tables);
                WordTableRow row = Assert.Single(table.Rows);
                Assert.Equal(2, row.Cells.Count);
                Assert.Equal(2, row.Cells[0].Paragraphs.Count);
                Assert.Equal("A1 first", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("A1 second", row.Cells[0].Paragraphs[1].Text);
                Assert.Equal("B1", row.Cells[1].Paragraphs[0].Text);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => result.Document.Save(docPath));
                Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "doc-multiple-sections-present");
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphBoundarySectionBreaks() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithTwoSectionPageSetup();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, document.Sections.Count);
                Assert.Equal("Portrait section", Assert.Single(document.Sections[0].Paragraphs).Text);
                Assert.Equal("Landscape section", Assert.Single(document.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, document.Sections[1].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(document.Sections[1].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(document.Sections[1].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(document.Sections[1].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(document.Sections[1].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(document.Sections[1].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(document.Sections[1].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Portrait section", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Landscape section", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.Sections[1].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsFirstPageSectionFlag() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithTitlePageSectionFlag();

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.Empty(result.UnsupportedFeatures);

            WordDocument document = result.Document;
            WordSection section = Assert.Single(document.Sections);
            Assert.True(section.PageSetup.DifferentFirstPage);
            Assert.Equal("First-page section", Assert.Single(section.Paragraphs).Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionColumns() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionColumns();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Column section", Assert.Single(document.Paragraphs).Text);
                Assert.Equal(2, document.Sections[0].ColumnCount);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), document.Sections[0].ColumnsSpace);
                Assert.True(document.Sections[0].HasColumnSeparator);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections[0].ColumnCount);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), reloaded.Sections[0].ColumnsSpace);
                Assert.True(reloaded.Sections[0].HasColumnSeparator);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionPageNumbering() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionPageNumbering();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Page-numbered section", Assert.Single(document.Paragraphs).Text);
                PageNumberType pageNumberType = Assert.IsType<PageNumberType>(WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<PageNumberType>());
                Assert.Equal(3, pageNumberType.Start?.Value);
                Assert.Equal(NumberFormatValues.UpperRoman, pageNumberType.Format?.Value);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                PageNumberType reloadedPageNumberType = Assert.IsType<PageNumberType>(WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<PageNumberType>());
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(3, reloadedPageNumberType.Start?.Value);
                Assert.Equal(NumberFormatValues.UpperRoman, reloadedPageNumberType.Format?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionRtlGutter() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionRtlGutter();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("RTL gutter section", Assert.Single(document.Paragraphs).Text);
                Assert.True(document.Sections[0].RtlGutter);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.True(reloaded.Sections[0].RtlGutter);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionVerticalAlignment() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionVerticalAlignment();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Vertically centered section", Assert.Single(document.Paragraphs).Text);
                VerticalTextAlignmentOnPage verticalAlignment = WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<VerticalTextAlignmentOnPage>()!;
                Assert.NotNull(verticalAlignment);
                Assert.Equal(VerticalJustificationValues.Center, verticalAlignment.Val?.Value);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                VerticalTextAlignmentOnPage reloadedVerticalAlignment = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<VerticalTextAlignmentOnPage>()!;
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.NotNull(reloadedVerticalAlignment);
                Assert.Equal(VerticalJustificationValues.Center, reloadedVerticalAlignment.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionLineNumbering() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionLineNumbering();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Line-numbered section", Assert.Single(document.Paragraphs).Text);
                LineNumberType lineNumbering = WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<LineNumberType>()!;
                Assert.NotNull(lineNumbering);
                Assert.Equal(2, (int?)lineNumbering.CountBy?.Value);
                Assert.Equal("360", lineNumbering.Distance?.Value);
                Assert.Equal(10, (int?)lineNumbering.Start?.Value);
                Assert.Equal(LineNumberRestartValues.NewSection, lineNumbering.Restart?.Value);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                LineNumberType reloadedLineNumbering = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<LineNumberType>()!;
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.NotNull(reloadedLineNumbering);
                Assert.Equal(2, (int?)reloadedLineNumbering.CountBy?.Value);
                Assert.Equal("360", reloadedLineNumbering.Distance?.Value);
                Assert.Equal(10, (int?)reloadedLineNumbering.Start?.Value);
                Assert.Equal(LineNumberRestartValues.NewSection, reloadedLineNumbering.Restart?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsSectionNoteSettings() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionNoteSettings();
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

                result.EnsureNoImportErrors();
                Assert.Empty(result.UnsupportedFeatures);

                WordDocument document = result.Document;
                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Note settings section", Assert.Single(document.Paragraphs).Text);
                Assert.Equal(FootnotePositionValues.BeneathText, WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<FootnoteProperties>()?.FootnotePosition?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachPage, WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(3, (int?)WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.UpperLetter, WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingFormat?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachSection, WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(9, (int?)WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.LowerLetter, WordPartXml.SectionProperties(document.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingFormat?.Val?.Value);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(FootnotePositionValues.BeneathText, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.FootnotePosition?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachPage, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(3, (int?)WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.UpperLetter, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingFormat?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachSection, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(9, (int?)WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.LowerLetter, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingFormat?.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsEvenOddHeaderDocumentFlag() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithFacingPagesDop("Facing pages body");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.Empty(result.UnsupportedFeatures);

            WordDocument document = result.Document;
            Assert.True(document.PageSetup.DifferentOddAndEvenPages);
            WordSection section = Assert.Single(document.Sections);
            Assert.True(section.PageSetup.DifferentOddAndEvenPages);
            Assert.NotNull(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
            Assert.NotNull(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Even));
            Assert.Equal("Facing pages body", Assert.Single(section.Paragraphs).Text);
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsEndnotePlacementDop() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithEndnotePlacementDop(0, "Section-end endnotes");

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.Empty(result.UnsupportedFeatures);

            WordDocument document = result.Document;
            WordSection section = Assert.Single(document.Sections);
            Assert.Equal("Section-end endnotes", Assert.Single(section.Paragraphs).Text);
            Assert.Equal(EndnotePositionValues.SectionEnd, WordPartXml.SectionProperties(section).GetFirstChild<EndnoteProperties>()?.EndnotePosition?.Val?.Value);

            byte[] documentEndDocBytes = LegacyDocTestBuilder.CreateSimpleDocWithEndnotePlacementDop(3, "Document-end endnotes");
            using LegacyDocLoadResult documentEndResult = WordDocument.LoadLegacyDocWithReport(new MemoryStream(documentEndDocBytes));

            documentEndResult.EnsureNoImportErrors();
            Assert.Empty(documentEndResult.UnsupportedFeatures);
            Assert.Equal(EndnotePositionValues.DocumentEnd, WordPartXml.SectionProperties(Assert.Single(documentEndResult.Document.Sections)).GetFirstChild<EndnoteProperties>()?.EndnotePosition?.Val?.Value);
        }

        [Theory]
        [InlineData(0, "continuous", "Continuous section")]
        [InlineData(1, "nextColumn", "Next-column section")]
        [InlineData(2, "nextPage", "Next-page section")]
        [InlineData(3, "evenPage", "Even-page section")]
        [InlineData(4, "oddPage", "Odd-page section")]
        public void LegacyDoc_LoadLegacyDocWithReport_ProjectsParagraphBoundarySectionBreakType(int sectionBreakOperand, string expectedSectionTypeKey, string sectionText) {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithSectionBreakKind(sectionBreakOperand, sectionText);

            using LegacyDocLoadResult result = WordDocument.LoadLegacyDocWithReport(new MemoryStream(docBytes));

            result.EnsureNoImportErrors();
            Assert.Empty(result.UnsupportedFeatures);

            WordDocument document = result.Document;
            Assert.True(document.SourceFormat == WordFileFormat.Doc);
            Assert.Equal(2, document.Sections.Count);
            Assert.Equal("Before continuous section", Assert.Single(document.Sections[0].Paragraphs).Text);
            Assert.Equal(sectionText, Assert.Single(document.Sections[1].Paragraphs).Text);
            Assert.Equal(WordEnum<WordSectionBreakType>(GetSectionMarkValue(expectedSectionTypeKey)), document.Sections[1].BreakType);
        }

        [Fact]
        public void LegacyDoc_NormalLoad_ExposesCompoundFeaturesOnProjectedDocument() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Normal load with compound features");

            using WordDocument document = WordDocument.Load(new MemoryStream(docBytes));

            Assert.True(document.SourceFormat == WordFileFormat.Doc);
            Assert.Empty(document.LegacyDocUnsupportedFeatures);
            Assert.Equal(2, document.LegacyDocCompoundFeatures.Count);
            Assert.Contains(document.LegacyDocCompoundFeatures, feature => feature.Kind == DocCompoundFeatureKind.VbaProject);
            Assert.Contains(document.LegacyDocCompoundFeatures, feature => feature.Kind == DocCompoundFeatureKind.OleObject);

            WordFeatureReport report = document.InspectFeatures();
            WordFeatureFinding finding = Assert.Single(report.PreservedFeatures, feature => feature.Name == "Legacy DOC compound storage");
            Assert.Equal(2, finding.Count);
            Assert.Contains(finding.Details, detail => detail.Contains("VbaProject", StringComparison.Ordinal));
            Assert.Contains(finding.Details, detail => detail.Contains("OleObject", StringComparison.Ordinal));
        }

        [Fact]
        public void LegacyDoc_LoadLegacyDoc_CompoundFeatureMetadataStillBlocksNativeDocResave() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Quiet compound features");
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.LoadLegacyDoc(
                    new MemoryStream(docBytes),
                    new LegacyDocImportOptions { ReportUnsupportedContent = false });

                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(document.LegacyDocUnsupportedFeatures);
                Assert.Equal(2, document.LegacyDocCompoundFeatures.Count);
                Assert.Contains(document.LegacyDocCompoundFeatures, feature => feature.Kind == DocCompoundFeatureKind.VbaProject);
                Assert.Contains(document.LegacyDocCompoundFeatures, feature => feature.Kind == DocCompoundFeatureKind.OleObject);
                Assert.DoesNotContain(document.LegacyDocImportDiagnostics, diagnostic => diagnostic.Code == "doc-macros-present");
                Assert.DoesNotContain(document.LegacyDocImportDiagnostics, diagnostic => diagnostic.Code == "doc-ole-objects-present");

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("saving is blocked", exception.Message.ToLowerInvariant());
                Assert.Contains("LegacyDocCompoundFeatures", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NormalLoad_BlocksSaveOnDisposeForLegacyDocProjection() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDoc("No autosave"));

                NotSupportedException exception = Assert.Throws<NotSupportedException>(() => WordDocument.Load(docPath, new WordLoadOptions {
                    PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose
                }));

                Assert.Contains("SaveOnDispose is not supported", exception.Message);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NormalLoad_IgnoresLowLevelOpenXmlAutoSave() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDoc("No open settings autosave"));

                using WordDocument document = WordDocument.Load(docPath, new WordLoadOptions {
                    PackageOptions = new OfficeOpenXmlPackageOptions()
                });

                Assert.Equal(OfficeIMO.DocumentPersistenceMode.Explicit, document.PersistenceMode);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NormalLoad_HonorsReadOnlyForLegacyDocProjection() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                File.WriteAllBytes(docPath, LegacyDocTestBuilder.CreateSimpleDocWithUnsupportedFeatureStorage("Read only legacy doc"));

                using WordDocument document = WordDocument.Load(docPath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });

                Assert.True(document.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(FileAccess.Read, document.FileOpenAccess);
                Assert.True(
                    document.LegacyDocUnsupportedFeatures.Count
                    + document.LegacyDocPreservedFeatures.Count
                    + document.LegacyDocCompoundFeatures.Count > 0);
                Assert.Throws<InvalidOperationException>(() => document.Save());
                using var output = new MemoryStream();
                Assert.Throws<InvalidOperationException>(() => document.Save(output));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NormalLoad_RoutesNonSeekableDocStreamThroughLegacyReader() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Non-seekable legacy doc");

            using var stream = new NonSeekableReadStream(docBytes);
            using WordDocument document = WordDocument.Load(stream);

            Assert.True(document.SourceFormat == WordFileFormat.Doc);
            WordParagraph paragraph = Assert.Single(document.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
            Assert.Equal("Non-seekable legacy doc", paragraph.Text);
        }

        [Fact]
        public void LegacyDoc_NormalLoad_RoutesSeekableDocStreamFromBeginningAndRestoresPosition() {
            byte[] docBytes = LegacyDocTestBuilder.CreateSimpleDoc("Seekable legacy doc");
            using var stream = new MemoryStream(docBytes);
            stream.Position = stream.Length;

            using WordDocument document = WordDocument.Load(stream);

            Assert.True(document.SourceFormat == WordFileFormat.Doc);
            Assert.Equal(docBytes.Length, stream.Position);
            WordParagraph paragraph = Assert.Single(document.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
            Assert.Equal("Seekable legacy doc", paragraph.Text);
        }

        [Fact]
        public void LegacyDoc_NormalLoad_BlocksSaveOnDisposeForBufferedNonSeekableOpenXmlStream() {
            byte[] docxBytes;
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Non-seekable Open XML package");
                docxBytes = document.ToBytes();
            }

            using var stream = new NonSeekableReadStream(docxBytes);

            ArgumentException exception = Assert.Throws<ArgumentException>(() => {
                using WordDocument _ = WordDocument.Load(stream, new WordLoadOptions {
                    PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose
                });
            });

            Assert.Contains("SaveOnDispose", exception.Message);
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Zażółć gęślą jaźń");
                    document.AddParagraph("Second plain paragraph");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(docPath, reloaded.FilePath);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                string[] paragraphs = reloaded.Paragraphs
                    .Select(paragraph => paragraph.Text)
                    .Where(text => !string.IsNullOrEmpty(text))
                    .ToArray();
                Assert.Equal(new[] { "Zażółć gęślą jaźń", "Second plain paragraph" }, paragraphs);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocExternalHyperlinksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Visit ");
                    paragraph.AddHyperlink("OfficeIMO", new Uri("https://officeimo.net/docs"), new WordHyperlinkOptions { ApplyStyle = true });
                    paragraph.AddText(" today");

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].Paragraphs[0].AddHyperlink("Table link", new Uri("mailto:support@example.org"), new WordHyperlinkOptions { ApplyStyle = true });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                string visibleText = string.Concat(reloaded.Paragraphs.Select(paragraph => paragraph.Text));
                Assert.Contains("Visit ", visibleText);
                Assert.Contains(" today", visibleText);
                Assert.DoesNotContain("HYPERLINK", visibleText);
                Assert.DoesNotContain(visibleText, character => character == '\u0013');
                Assert.DoesNotContain(visibleText, character => character == '\u0014');
                Assert.DoesNotContain(visibleText, character => character == '\u0015');
                WordHyperlink? bodyHyperlink = reloaded.Hyperlinks.FirstOrDefault(link => link.Text == "OfficeIMO");
                Assert.NotNull(bodyHyperlink);
                Assert.Equal("OfficeIMO", bodyHyperlink.Text);
                Assert.Equal("https://officeimo.net/docs", bodyHyperlink.Uri?.ToString());

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordHyperlink? tableHyperlink = reloadedTable.Rows[0].Cells[0].Paragraphs
                    .SelectMany(paragraph => paragraph.GetRuns())
                    .Where(run => run.IsHyperlink)
                    .Select(run => run.Hyperlink)
                    .FirstOrDefault(link => link?.Text == "Table link");
                Assert.NotNull(tableHyperlink);
                Assert.Equal("Table link", tableHyperlink.Text);
                Assert.Equal("mailto:support@example.org", tableHyperlink.Uri?.ToString());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocExternalHyperlinksWithTabsAndBreaksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Mixed ");
                    paragraph.AddHyperlink("A", new Uri("https://officeimo.net/mixed"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, paragraph.Hyperlink!.ElementNode, hyperlink => {
                        hyperlink.Append(new Run(new TabChar()));
                        hyperlink.Append(new Run(new Text("B") { Space = SpaceProcessingModeValues.Preserve }));
                        hyperlink.Append(new Run(new Break()));
                        hyperlink.Append(new Run(new Text("C") { Space = SpaceProcessingModeValues.Preserve }));
                        hyperlink.Append(new Run(new CarriageReturn()));
                        hyperlink.Append(new Run(new Text("R") { Space = SpaceProcessingModeValues.Preserve }));
                        hyperlink.Append(new Run(new Break { Type = BreakValues.Column }));
                        hyperlink.Append(new Run(new Text("D") { Space = SpaceProcessingModeValues.Preserve }));
                        hyperlink.Append(new Run(new Break { Type = BreakValues.Page }));
                        hyperlink.Append(new Run(new Text("E") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordHyperlink mixedLink = Assert.Single(reloaded.Hyperlinks, link => link.Uri?.ToString() == "https://officeimo.net/mixed");
                Assert.Equal("ABCRDE", GetHyperlinkText(ReadHyperlinkXml(mixedLink)));
                Assert.Single(ReadHyperlinkXml(mixedLink).Descendants<TabChar>());
                IReadOnlyList<Break> breaks = ReadHyperlinkXml(mixedLink).Descendants<Break>().ToArray();
                Assert.Equal(4, breaks.Count);
                Assert.Null(breaks[0].Type);
                Assert.Null(breaks[1].Type);
                Assert.Equal(BreakValues.Column, breaks[2].Type!.Value);
                Assert.Equal(BreakValues.Page, breaks[3].Type!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocInternalBookmarkHyperlinksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Jump ").AddBookmarkLink("inside", "TargetBookmark", new WordHyperlinkOptions { ApplyStyle = true });
                    document.AddParagraph("Target").AddBookmark("TargetBookmark");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TargetBookmark");
                WordHyperlink hyperlink = Assert.Single(reloaded.Hyperlinks, link => link.Anchor == "TargetBookmark");
                Assert.Equal("inside", hyperlink.Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "42", Name = "RangeBookmark" },
                            new Run(new Text("Marked") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "42" },
                            new Run(new Text(" tail") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "RangeBookmark");

                Paragraph reloadedParagraph = Assert.Single(WordPartXml.Body(reloaded).Elements<Paragraph>());
                Assert.Equal("Marked tail", reloadedParagraph.InnerText);
                OpenXmlElement[] content = reloadedParagraph.ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[0]);
                Assert.Equal("RangeBookmark", bookmarkStart.Name?.Value);
                Assert.Equal("Marked", Assert.IsType<Text>(Assert.IsType<Run>(content[1]).FirstChild).Text);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[2]);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCrossParagraphBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph firstParagraph = document.AddParagraph();
                    firstParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "43", Name = "CrossParagraphBookmark" },
                            new Run(new Text("First") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordParagraph secondParagraph = document.AddParagraph();
                    secondParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new Run(new Text("Second") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "43" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "CrossParagraphBookmark");

                Paragraph[] paragraphs = WordPartXml.Body(reloaded).Elements<Paragraph>().ToArray();
                Assert.Equal(2, paragraphs.Length);
                OpenXmlElement[] firstContent = paragraphs[0].ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                OpenXmlElement[] secondContent = paragraphs[1].ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                Assert.Equal(2, firstContent.Length);
                Assert.Equal(2, secondContent.Length);
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(firstContent[0]);
                Assert.Equal("CrossParagraphBookmark", bookmarkStart.Name?.Value);
                Assert.Equal("First", Assert.IsType<Text>(Assert.IsType<Run>(firstContent[1]).FirstChild).Text);
                Assert.Equal("Second", Assert.IsType<Text>(Assert.IsType<Run>(secondContent[0]).FirstChild).Text);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(secondContent[1]);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
                Assert.DoesNotContain(firstContent, element => element is BookmarkEnd);
                Assert.DoesNotContain(secondContent, element => element is BookmarkStart);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBodyLevelBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph firstParagraph = document.AddParagraph("First");
                    WordParagraph secondParagraph = document.AddParagraph("Second");
                    WordPartXml.EditBody(document, body => {
                        body.InsertBefore(new BookmarkStart { Id = "44", Name = "BodyLevelBookmark" }, body.Elements<Paragraph>().Single(item => item.InnerText == firstParagraph.Text));
                        body.InsertBefore(new BookmarkEnd { Id = "44" }, body.Elements<Paragraph>().Single(item => item.InnerText == secondParagraph.Text));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "BodyLevelBookmark");

                Paragraph[] paragraphs = WordPartXml.Body(reloaded).Elements<Paragraph>().ToArray();
                Assert.Collection(
                    paragraphs,
                    paragraph => Assert.Equal("First", paragraph.InnerText),
                    paragraph => Assert.Equal("Second", paragraph.InnerText));
                OpenXmlElement[] firstContent = paragraphs[0].ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                OpenXmlElement[] secondContent = paragraphs[1].ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();

                Assert.Collection(
                    firstContent,
                    element => {
                        BookmarkStart start = Assert.IsType<BookmarkStart>(element);
                        Assert.Equal("BodyLevelBookmark", start.Name?.Value);
                    },
                    element => Assert.Equal("First", Assert.IsType<Text>(Assert.IsType<Run>(element).FirstChild).Text));
                Assert.Collection(
                    secondContent,
                    element => Assert.IsType<BookmarkEnd>(element),
                    element => Assert.Equal("Second", Assert.IsType<Text>(Assert.IsType<Run>(element).FirstChild).Text));
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(firstContent[0]);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(secondContent[0]);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
                    paragraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "51", Name = "TableCellBookmark" },
                            new Run(new Text("Marked") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "51" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TableCellBookmark");

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph reloadedParagraph = Assert.Single(
                    reloadedTable.Rows[0].Cells[0].Paragraphs,
                    paragraph => paragraph.Bookmark?.Name == "TableCellBookmark");
                Assert.Equal("Marked", reloadedParagraph.Xml().InnerText);

                TableCell reloadedCell = Assert.Single(WordPartXml.Body(reloaded).Descendants<TableCell>());
                Paragraph openXmlParagraph = Assert.Single(
                    reloadedCell.Elements<Paragraph>(),
                    paragraph => paragraph.ChildElements.OfType<BookmarkStart>().Any());
                OpenXmlElement[] content = openXmlParagraph.ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                Assert.Equal(3, content.Length);
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[0]);
                Assert.Equal("TableCellBookmark", bookmarkStart.Name?.Value);
                Assert.Equal("Marked", Assert.IsType<Text>(Assert.IsType<Run>(content[1]).FirstChild).Text);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[2]);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellLevelBookmarkBoundariesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body before table cell level bookmark");
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordTableCell cell = table.Rows[0].Cells[0];
                    cell.Edit(c => {
                        c.RemoveAllChildren<Paragraph>();
                        c.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC table cell content control bookmark" }),
                            new SdtContentBlock(
                                new BookmarkStart { Id = "57", Name = "TableCellLevelBookmark" },
                                new Paragraph(new Run(new Text("CellBoundaryOne") { Space = SpaceProcessingModeValues.Preserve })),
                                new SdtBlock(
                                    new SdtProperties(new SdtAlias { Val = "Legacy DOC nested table cell content control bookmark" }),
                                    new SdtContentBlock(
                                        new BookmarkEnd { Id = "57" },
                                        new Paragraph(new Run(new Text("CellBoundaryTwo") { Space = SpaceProcessingModeValues.Preserve })))))));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TableCellLevelBookmark");

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell reloadedCell = reloadedTable.Rows[0].Cells[0];
                WordParagraph firstParagraph = AssertSingleParagraphWithBookmarkStart(reloadedCell.Paragraphs, "TableCellLevelBookmark");
                WordParagraph secondParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedCell.Paragraphs,
                    AssertBookmarkStartId(firstParagraph, "TableCellLevelBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstParagraph, secondParagraph, "TableCellLevelBookmark", "CellBoundaryOne", "CellBoundaryTwo");
                Assert.Empty(reloadedCell.Xml().Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableLevelBookmarkBoundariesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Before table bookmark");
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("TableBookmarkCell", removeExistingParagraphs: true);
                    document.AddParagraph("After table bookmark");

                    WordPartXml.EditBody(document, body => {
                        Table sdkTable = body.Elements<Table>().Single();
                        body.InsertBefore(new BookmarkStart { Id = "52", Name = "TableLevelBookmark" }, sdkTable);
                        body.InsertAfter(new BookmarkEnd { Id = "52" }, sdkTable);
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TableLevelBookmark");

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Contains(reloadedTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Text == "TableBookmarkCell");

                Body reloadedBody = WordPartXml.Body(reloaded);
                Table tableElement = Assert.Single(reloadedBody.Elements<Table>());
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(tableElement.PreviousSibling());
                Assert.Equal("TableLevelBookmark", bookmarkStart.Name?.Value);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(tableElement.NextSibling());
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableChildBoundaryBookmarksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Before table child bookmark");
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("TableChildBookmarkCell", removeExistingParagraphs: true);
                    document.AddParagraph("After table child bookmark");

                    table.Edit(t => {
                        TableRow row = Assert.Single(t.Elements<TableRow>());
                        t.InsertBefore(new BookmarkStart { Id = "58", Name = "TableChildBoundaryBookmark" }, row);
                        OpenXmlElement afterRow = t.InsertAfter(new BookmarkEnd { Id = "58" }, row)!;
                        afterRow = t.InsertAfter(new BookmarkStart { Id = "60", Name = "AfterTableChildZeroLengthBookmark" }, afterRow)!;
                        t.InsertAfter(new BookmarkEnd { Id = "60" }, afterRow);
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TableChildBoundaryBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "AfterTableChildZeroLengthBookmark");

                Body reloadedBody = WordPartXml.Body(reloaded);
                Table tableElement = Assert.Single(reloadedBody.Elements<Table>());
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(tableElement.PreviousSibling());
                Assert.Equal("TableChildBoundaryBookmark", bookmarkStart.Name?.Value);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(tableElement.NextSibling());
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
                BookmarkStart zeroLengthStart = Assert.IsType<BookmarkStart>(bookmarkEnd.NextSibling());
                Assert.Equal("AfterTableChildZeroLengthBookmark", zeroLengthStart.Name?.Value);
                BookmarkEnd zeroLengthEnd = Assert.IsType<BookmarkEnd>(zeroLengthStart.NextSibling());
                Assert.Equal(zeroLengthStart.Id?.Value, zeroLengthEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBeforeTableZeroLengthBookmarkAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Before table marker");
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("BeforeBookmarkCell", removeExistingParagraphs: true);

                    WordPartXml.EditBody(document, body => {
                        Table sdkTable = body.Elements<Table>().Single();
                        body.InsertBefore(new BookmarkStart { Id = "54", Name = "BeforeTableBookmark" }, sdkTable);
                        body.InsertBefore(new BookmarkEnd { Id = "54" }, sdkTable);
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "BeforeTableBookmark");

                Body reloadedBody = WordPartXml.Body(reloaded);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Contains(reloadedTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Text == "BeforeBookmarkCell");
                BookmarkStart bookmarkStart = Assert.Single(
                    reloadedBody.Descendants<BookmarkStart>(),
                    bookmark => bookmark.Name?.Value == "BeforeTableBookmark");
                BookmarkEnd bookmarkEnd = Assert.Single(
                    reloadedBody.Descendants<BookmarkEnd>(),
                    bookmark => bookmark.Id?.Value == bookmarkStart.Id?.Value);
                Assert.Equal("BeforeTableBookmark", bookmarkStart.Name?.Value);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocAfterTableZeroLengthBookmarkAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("AfterBookmarkCell", removeExistingParagraphs: true);
                    document.AddParagraph("After table marker");

                    WordPartXml.EditBody(document, body => {
                        OpenXmlElement afterAnchor = body.InsertAfter(new BookmarkStart { Id = "53", Name = "AfterTableBookmark" }, body.Elements<Table>().Single())!;
                        body.InsertAfter(new BookmarkEnd { Id = "53" }, afterAnchor);
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "AfterTableBookmark");

                Body reloadedBody = WordPartXml.Body(reloaded);
                Table tableElement = Assert.Single(reloadedBody.Elements<Table>());
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(tableElement.NextSibling());
                Assert.Equal("AfterTableBookmark", bookmarkStart.Name?.Value);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(bookmarkStart.NextSibling());
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphToTableBookmarkBoundaryAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.Edit(p => {
                        p.Append(
                            new BookmarkStart { Id = "55", Name = "ParagraphToTableBookmark" },
                            new Run(new Text("Before table range") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("ParagraphToTableCell", removeExistingParagraphs: true);

                    WordPartXml.EditBody(document, body => body.InsertAfter(new BookmarkEnd { Id = "55" }, body.Elements<Table>().Single()));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "ParagraphToTableBookmark");

                Body reloadedBody = WordPartXml.Body(reloaded);
                Paragraph reloadedParagraph = Assert.Single(reloadedBody.Elements<Paragraph>(), paragraph => paragraph.InnerText == "Before table range");
                BookmarkStart bookmarkStart = Assert.Single(reloadedParagraph.ChildElements.OfType<BookmarkStart>());
                Assert.Equal("ParagraphToTableBookmark", bookmarkStart.Name?.Value);

                Table tableElement = Assert.Single(reloadedBody.Elements<Table>());
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(tableElement.NextSibling());
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableToParagraphBookmarkBoundaryAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("TableToParagraphCell", removeExistingParagraphs: true);
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.Edit(p => {
                        p.Append(
                            new BookmarkEnd { Id = "56" },
                            new Run(new Text("After table range") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordPartXml.EditBody(document, body => body.InsertBefore(new BookmarkStart { Id = "56", Name = "TableToParagraphBookmark" }, body.Elements<Table>().Single()));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "TableToParagraphBookmark");

                Body reloadedBody = WordPartXml.Body(reloaded);
                Table tableElement = Assert.Single(reloadedBody.Elements<Table>());
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(tableElement.PreviousSibling());
                Assert.Equal("TableToParagraphBookmark", bookmarkStart.Name?.Value);

                Paragraph reloadedParagraph = Assert.Single(reloadedBody.Elements<Paragraph>(), paragraph => paragraph.InnerText == "After table range");
                BookmarkEnd bookmarkEnd = Assert.Single(reloadedParagraph.ChildElements.OfType<BookmarkEnd>());
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedHyperlinkRunsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Open ");
                paragraph.AddHyperlink("site", new Uri("https://officeimo.net/docs"), new WordHyperlinkOptions { ApplyStyle = true });
                WordNodeXml.Edit<Hyperlink>(document, paragraph.Hyperlink!.ElementNode, h => h.AppendChild(new Run(new FootnoteReference { Id = 1 })));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("footnote and endnote references", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksMacroProjectsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string macroPath = Path.Combine(_directoryDocuments, "vbaProject.bin");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Macro project");
                document.AddMacro(macroPath);

                Assert.True(document.HasMacros);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("macro", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHyperlinkInlineContentControlsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph bodyParagraph = document.AddParagraph("Body ");
                    bodyParagraph.AddHyperlink("placeholder", new Uri("https://officeimo.net/body-inline-control"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, bodyParagraph.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC body hyperlink inline content control", "BodyLinkOne", "BodyLinkNested", "BodyLinkTwo"));

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph cellParagraph = table.Rows[0].Cells[0].AddParagraph("Cell ", removeExistingParagraphs: true);
                    cellParagraph.AddHyperlink("placeholder", new Uri("mailto:cell@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, cellParagraph.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC table hyperlink inline content control", "CellLinkOne", "CellLinkNested", "CellLinkTwo"));

                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    WordParagraph headerParagraph = section.PageSetup.Header.AddParagraph("Header ");
                    headerParagraph.AddHyperlink("placeholder", new Uri("https://officeimo.net/header-inline-control"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, headerParagraph.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC header hyperlink inline content control", "HeaderLinkOne", "HeaderLinkNested", "HeaderLinkTwo"));

                    WordParagraph footerParagraph = section.PageSetup.Footer.AddParagraph("Footer ");
                    footerParagraph.AddHyperlink("placeholder", new Uri("mailto:footer@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footerParagraph.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC footer hyperlink inline content control", "FooterLinkOne", "FooterLinkNested", "FooterLinkTwo"));

                    WordParagraph noteReferences = document.AddParagraph("Notes ");
                    WordParagraph footnoteReference = noteReferences.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.AddHyperlink("placeholder", new Uri("https://officeimo.net/footnote-inline-control"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footnoteBody.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC footnote hyperlink inline content control", "FootnoteLinkOne", "FootnoteLinkNested", "FootnoteLinkTwo"));

                    WordParagraph endnoteReference = noteReferences.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.AddHyperlink("placeholder", new Uri("mailto:endnote@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, endnoteBody.Hyperlink!.ElementNode, h => ReplaceHyperlinkDisplayWithInlineContentControl(h, "Legacy DOC endnote hyperlink inline content control", "EndnoteLinkOne", "EndnoteLinkNested", "EndnoteLinkTwo"));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);

                WordHyperlink bodyLink = Assert.Single(DistinctHyperlinks(reloaded.Hyperlinks), link => GetHyperlinkText(ReadHyperlinkXml(link)) == "BodyLinkOneBodyLinkNestedBodyLinkTwo");
                Assert.Equal("https://officeimo.net/body-inline-control", bodyLink.Uri?.ToString());

                WordHyperlink tableLink = Assert.Single(
                    DistinctHyperlinks(Assert.Single(reloaded.Tables).Rows[0].Cells[0].Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "CellLinkOneCellLinkNestedCellLinkTwo")!;
                Assert.Equal("mailto:cell@example.org", tableLink.Uri?.ToString());

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordHyperlink headerLink = Assert.Single(
                    DistinctHyperlinks(reloadedSection.PageSetup.Header.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "HeaderLinkOneHeaderLinkNestedHeaderLinkTwo")!;
                Assert.Equal("https://officeimo.net/header-inline-control", headerLink.Uri?.ToString());

                WordHyperlink footerLink = Assert.Single(
                    DistinctHyperlinks(reloadedSection.PageSetup.Footer.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "FooterLinkOneFooterLinkNestedFooterLinkTwo")!;
                Assert.Equal("mailto:footer@example.org", footerLink.Uri?.ToString());

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                WordHyperlink footnoteLink = Assert.Single(
                    DistinctHyperlinks(footnote.Paragraphs!.Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "FootnoteLinkOneFootnoteLinkNestedFootnoteLinkTwo")!;
                Assert.Equal("https://officeimo.net/footnote-inline-control", footnoteLink.Uri?.ToString());

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                WordHyperlink endnoteLink = Assert.Single(
                    DistinctHyperlinks(endnote.Paragraphs!.Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "EndnoteLinkOneEndnoteLinkNestedEndnoteLinkTwo")!;
                Assert.Equal("mailto:endnote@example.org", endnoteLink.Uri?.ToString());

                Assert.Empty(WordPartXml.Document(reloaded).Descendants<SdtRun>());
                Assert.Empty(WordPartXml.Headers(reloaded).SelectMany(part => part.Descendants<SdtRun>()));
                Assert.Empty(WordPartXml.Footers(reloaded).SelectMany(part => part.Descendants<SdtRun>()));
                Assert.Empty(WordPartXml.Footnotes(reloaded)!.Descendants<SdtRun>());
                Assert.Empty(WordPartXml.Endnotes(reloaded)!.Descendants<SdtRun>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocDefaultHeaderFooterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with header footer");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    section.PageSetup.Header.AddParagraph("Saved header");
                    section.PageSetup.Footer.AddParagraph("Saved footer");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0x54) > 0);
                Assert.Equal(56, BitConverter.ToInt32(wordDocumentStream, 0xF6));

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Body with header footer", Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.NotNull(reloadedSection.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
                Assert.NotNull(reloadedSection.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
                Assert.Equal("Saved header", Assert.Single(reloadedSection.PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Saved footer", Assert.Single(reloadedSection.PageSetup.Footer.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFooterPageNumberFieldAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with footer page number");
                    WordFooter footer = document.Sections[0].PageSetup.Footer;
                    footer.AddParagraph("Page ").AddPageNumber();

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains((byte)LegacyDocField.Begin, wordDocumentStream);
                Assert.Contains((byte)LegacyDocField.Separator, wordDocumentStream);
                Assert.Contains((byte)LegacyDocField.End, wordDocumentStream);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordParagraph footerParagraph = Assert.Single(
                    reloaded.Sections[0].PageSetup.Footer.Paragraphs,
                    paragraph => paragraph.Text == "Page ");
                Assert.Equal("Page ", footerParagraph.Text);
                Assert.True(HasCachedPageField(footerParagraph));
                Assert.DoesNotContain("PAGE", footerParagraph.Xml().InnerText, StringComparison.Ordinal);
                Assert.DoesNotContain(footerParagraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                Assert.DoesNotContain(footerParagraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                Assert.DoesNotContain(footerParagraph.Xml().InnerText, character => character == LegacyDocField.End);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFooterTotalPagesFieldAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with footer total pages");
                    WordFooter footer = document.Sections[0].PageSetup.Footer;
                    footer.AddParagraph("Page ").AddPageNumber(includeTotalPages: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                IReadOnlyList<WordParagraph> footerParagraphs = reloaded.Sections[0].PageSetup.Footer.Paragraphs;
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == "Page ");
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == " of ");
                Assert.Contains(
                    footerParagraphs,
                    paragraph => HasCachedPageField(paragraph));
                SimpleField totalPagesField = Assert.Single(
                    DistinctParagraphNodes(footerParagraphs)
                        .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>())
                        .Distinct(),
                    field => field.Instruction?.Value?.Contains("NUMPAGES", StringComparison.OrdinalIgnoreCase) == true);
                Assert.Equal("[Document NumPages]", totalPagesField.InnerText);
                foreach (WordParagraph paragraph in footerParagraphs) {
                    Assert.DoesNotContain("PAGE", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain("NUMPAGES", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.End);
                }
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFooterPageNumberStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with styled footer page number");
                    WordFooter footer = document.Sections[0].PageSetup.Footer;
                    footer.AddPageNumber(WordPageNumberStyle.PageNumberXofY);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                IReadOnlyList<WordParagraph> footerParagraphs = reloaded.Sections[0].PageSetup.Footer.Paragraphs;
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == "Page ");
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == " of ");
                Assert.Contains(
                    footerParagraphs,
                    paragraph => HasCachedPageField(paragraph, "2", bold: true));
                SimpleField totalPagesField = Assert.Single(
                    DistinctParagraphNodes(footerParagraphs)
                        .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>())
                        .Distinct(),
                    field => field.Instruction?.Value?.Contains("NUMPAGES", StringComparison.OrdinalIgnoreCase) == true);
                Assert.Equal("2", totalPagesField.InnerText);
                Assert.All(totalPagesField.Descendants<Run>(), run => Assert.True(run.RunProperties?.Bold?.Val?.Value ?? run.RunProperties?.Bold != null));
                foreach (WordParagraph paragraph in footerParagraphs) {
                    Assert.DoesNotContain("PAGE", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain("NUMPAGES", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.End);
                }
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBodyComplexPageFieldsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body page ");
                    paragraph.AddField(WordFieldType.Page, advanced: true);
                    paragraph.AddText(" of ");
                    paragraph.AddField(WordFieldType.NumPages, advanced: true);
                    paragraph.AddText(" done");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                IReadOnlyList<WordParagraph> paragraphs = reloaded.Paragraphs;
                Assert.Contains(paragraphs, paragraph => paragraph.Text == "Body page ");
                Assert.Contains(paragraphs, paragraph => paragraph.Text == " of ");
                Assert.Contains(paragraphs, paragraph => paragraph.Text == " done");
                Assert.Contains(
                    paragraphs,
                    paragraph => HasCachedPageField(paragraph));
                SimpleField totalPagesField = Assert.Single(
                    DistinctParagraphNodes(paragraphs)
                        .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>())
                        .Distinct(),
                    field => field.Instruction?.Value?.Contains("NUMPAGES", StringComparison.OrdinalIgnoreCase) == true);
                Assert.Equal("[Document NumPages]", totalPagesField.InnerText);
                foreach (WordParagraph paragraph in paragraphs) {
                    Assert.DoesNotContain("PAGE", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain("NUMPAGES", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.End);
                }
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellComplexPageFieldsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph paragraph = table.Rows[0].Cells[0].AddParagraph("Cell page ", removeExistingParagraphs: true);
                    paragraph.AddField(WordFieldType.Page, advanced: true);
                    paragraph.AddText(" of ");
                    paragraph.AddField(WordFieldType.NumPages, advanced: true);
                    paragraph.AddText(" done");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                IReadOnlyList<WordParagraph> paragraphs = reloadedTable.Rows[0].Cells[0].Paragraphs;
                Assert.Contains(paragraphs, paragraph => paragraph.Text == "Cell page ");
                Assert.Contains(paragraphs, paragraph => paragraph.Text == " of ");
                Assert.Contains(paragraphs, paragraph => paragraph.Text == " done");
                Assert.Contains(
                    paragraphs,
                    paragraph => HasCachedPageField(paragraph));
                SimpleField totalPagesField = Assert.Single(
                    DistinctParagraphNodes(paragraphs)
                        .SelectMany(paragraph => paragraph.Xml().Descendants<SimpleField>())
                        .Distinct(),
                    field => field.Instruction?.Value?.Contains("NUMPAGES", StringComparison.OrdinalIgnoreCase) == true);
                Assert.Equal("[Document NumPages]", totalPagesField.InnerText);
                foreach (WordParagraph paragraph in paragraphs) {
                    Assert.DoesNotContain("PAGE", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain("NUMPAGES", paragraph.Xml().InnerText, StringComparison.Ordinal);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Begin);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.Separator);
                    Assert.DoesNotContain(paragraph.Xml().InnerText, character => character == LegacyDocField.End);
                }
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterEmptyParagraphsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with header footer blank lines");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    section.PageSetup.Header.AddParagraph("Header first");
                    section.PageSetup.Header.AddParagraph();
                    section.PageSetup.Header.AddParagraph("Header last");
                    section.PageSetup.Footer.AddParagraph("Footer first");
                    section.PageSetup.Footer.AddParagraph();
                    section.PageSetup.Footer.AddParagraph("Footer last");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);

                IReadOnlyList<WordParagraph> headerParagraphs = reloadedSection.PageSetup.Header.Paragraphs;
                Assert.Equal(3, headerParagraphs.Count);
                Assert.Equal("Header first", headerParagraphs[0].Text);
                Assert.Equal(string.Empty, headerParagraphs[1].Text);
                Assert.Equal("Header last", headerParagraphs[2].Text);

                IReadOnlyList<WordParagraph> footerParagraphs = reloadedSection.PageSetup.Footer.Paragraphs;
                Assert.Equal(3, footerParagraphs.Count);
                Assert.Equal("Footer first", footerParagraphs[0].Text);
                Assert.Equal(string.Empty, footerParagraphs[1].Text);
                Assert.Equal("Footer last", footerParagraphs[2].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with header bookmark");
                    WordParagraph headerParagraph = document.Sections[0].PageSetup.Header.AddParagraph();
                    headerParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "61", Name = "HeaderBookmark" },
                            new Run(new Text("HeaderMarked") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "61" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "HeaderBookmark");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph reloadedHeaderParagraph = Assert.Single(
                    reloadedSection.PageSetup.Header.Paragraphs,
                    paragraph => paragraph.Bookmark?.Name == "HeaderBookmark");
                Assert.Equal("HeaderMarked", reloadedHeaderParagraph.Xml().InnerText);

                OpenXmlElement[] content = reloadedHeaderParagraph.Xml().ChildElements
                    .Where(element => element is not ParagraphProperties)
                    .ToArray();
                Assert.Equal(3, content.Length);
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(content[0]);
                Assert.Equal("HeaderBookmark", bookmarkStart.Name?.Value);
                Assert.Equal("HeaderMarked", Assert.IsType<Text>(Assert.IsType<Run>(content[1]).FirstChild).Text);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(content[2]);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderCrossParagraphBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with cross header bookmark");
                    WordHeader header = document.Sections[0].PageSetup.Header;

                    WordParagraph firstHeaderParagraph = header.AddParagraph();
                    firstHeaderParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "62", Name = "HeaderCrossBookmark" },
                            new Run(new Text("HeaderFirst") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordParagraph secondHeaderParagraph = header.AddParagraph();
                    secondHeaderParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new Run(new Text("HeaderSecond") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "62" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "HeaderCrossBookmark");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph firstReloadedHeaderParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Header.Paragraphs, "HeaderCrossBookmark");
                WordParagraph secondReloadedHeaderParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedSection.PageSetup.Header.Paragraphs,
                    AssertBookmarkStartId(firstReloadedHeaderParagraph, "HeaderCrossBookmark"));
                AssertCrossParagraphBookmarkContent(firstReloadedHeaderParagraph, secondReloadedHeaderParagraph, "HeaderCrossBookmark", "HeaderFirst", "HeaderSecond");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterLevelBookmarkBoundariesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with header footer level bookmarks");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    WordHeader header = section.PageSetup.Header;
                    WordFooter footer = section.PageSetup.Footer;

                    WordParagraph firstHeaderParagraph = header.AddParagraph("HeaderFirst");
                    WordParagraph secondHeaderParagraph = header.AddParagraph("HeaderSecond");
                    header.Edit(document, story => {
                        story.InsertBefore(new BookmarkStart { Id = "63", Name = "HeaderLevelBookmark" }, story.Elements<Paragraph>().Single(p => p.InnerText == "HeaderFirst"));
                        story.InsertBefore(new BookmarkEnd { Id = "63" }, story.Elements<Paragraph>().Single(p => p.InnerText == "HeaderSecond"));
                    });

                    WordParagraph firstFooterParagraph = footer.AddParagraph("FooterFirst");
                    WordParagraph secondFooterParagraph = footer.AddParagraph("FooterSecond");
                    footer.Edit(document, story => {
                        story.InsertBefore(new BookmarkStart { Id = "64", Name = "FooterLevelBookmark" }, story.Elements<Paragraph>().Single(p => p.InnerText == "FooterFirst"));
                        story.InsertBefore(new BookmarkEnd { Id = "64" }, story.Elements<Paragraph>().Single(p => p.InnerText == "FooterSecond"));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "HeaderLevelBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "FooterLevelBookmark");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph firstReloadedHeaderParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Header.Paragraphs, "HeaderLevelBookmark");
                WordParagraph secondReloadedHeaderParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedSection.PageSetup.Header.Paragraphs,
                    AssertBookmarkStartId(firstReloadedHeaderParagraph, "HeaderLevelBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstReloadedHeaderParagraph, secondReloadedHeaderParagraph, "HeaderLevelBookmark", "HeaderFirst", "HeaderSecond");

                WordParagraph firstReloadedFooterParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Footer.Paragraphs, "FooterLevelBookmark");
                WordParagraph secondReloadedFooterParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedSection.PageSetup.Footer.Paragraphs,
                    AssertBookmarkStartId(firstReloadedFooterParagraph, "FooterLevelBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstReloadedFooterParagraph, secondReloadedFooterParagraph, "FooterLevelBookmark", "FooterFirst", "FooterSecond");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocEmptyHeaderFooterBookmarkStoriesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with empty header footer bookmarks");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];

                    WordParagraph headerParagraph = section.PageSetup.Header.AddParagraph();
                    headerParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "66", Name = "EmptyHeaderBookmark" },
                            new BookmarkEnd { Id = "66" });
                    });

                    WordParagraph footerParagraph = section.PageSetup.Footer.AddParagraph();
                    footerParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "67", Name = "EmptyFooterBookmark" },
                            new BookmarkEnd { Id = "67" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EmptyHeaderBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EmptyFooterBookmark");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph reloadedHeaderParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Header.Paragraphs, "EmptyHeaderBookmark");
                WordParagraph reloadedFooterParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Footer.Paragraphs, "EmptyFooterBookmark");

                Assert.Equal(string.Empty, reloadedHeaderParagraph.Text);
                Assert.Equal(string.Empty, reloadedFooterParagraph.Text);

                AssertZeroLengthBookmarkContent(reloadedHeaderParagraph, "EmptyHeaderBookmark");
                AssertZeroLengthBookmarkContent(reloadedFooterParagraph, "EmptyFooterBookmark");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterExternalHyperlinksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with linked header footer");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Header ");
                    header.AddHyperlink("site", new Uri("https://officeimo.net/header"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, header.Hyperlink!.ElementNode, h => {
                        h.Append(new Run(new TabChar()));
                        h.Append(new Run(new Text("tab") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new Break { Type = BreakValues.Column }));
                        h.Append(new Run(new Text("column") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new Break { Type = BreakValues.Page }));
                        h.Append(new Run(new Text("page") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    header.AddText(" done");
                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Footer ");
                    footer.AddHyperlink("mail", new Uri("mailto:footer@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footer.Hyperlink!.ElementNode, h => {
                        h.Append(new Run(new Break()));
                        h.Append(new Run(new Text("break") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new Break { Type = BreakValues.Column }));
                        h.Append(new Run(new Text("column") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new Break { Type = BreakValues.Page }));
                        h.Append(new Run(new Text("page") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    footer.AddText(" done");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                IReadOnlyList<WordParagraph> headerParagraphs = reloadedSection.PageSetup.Header.Paragraphs;
                IReadOnlyList<WordParagraph> footerParagraphs = reloadedSection.PageSetup.Footer.Paragraphs;
                Assert.NotEmpty(headerParagraphs);
                Assert.NotEmpty(footerParagraphs);
                Assert.DoesNotContain(headerParagraphs, paragraph => paragraph.Text.Contains("HYPERLINK", StringComparison.Ordinal));
                Assert.DoesNotContain(footerParagraphs, paragraph => paragraph.Text.Contains("HYPERLINK", StringComparison.Ordinal));

                WordHyperlink? headerLink = headerParagraphs
                    .SelectMany(paragraph => paragraph.GetRuns())
                    .Where(run => run.IsHyperlink)
                    .Select(run => run.Hyperlink)
                    .FirstOrDefault(link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "sitetabcolumnpage");
                Assert.NotNull(headerLink);
                Assert.Equal("https://officeimo.net/header", headerLink.Uri?.ToString());
                Assert.Equal("site\ttab\u000Ecolumn\fpage", GetHyperlinkDisplayText(ReadHyperlinkXml(headerLink)));
                Assert.Single(ReadHyperlinkXml(headerLink).Descendants<TabChar>());
                Break[] headerBreaks = ReadHyperlinkXml(headerLink).Descendants<Break>().ToArray();
                Assert.Equal(2, headerBreaks.Length);
                Assert.Equal(BreakValues.Column, headerBreaks[0].Type!.Value);
                Assert.Equal(BreakValues.Page, headerBreaks[1].Type!.Value);

                WordHyperlink? footerLink = footerParagraphs
                    .SelectMany(paragraph => paragraph.GetRuns())
                    .Where(run => run.IsHyperlink)
                    .Select(run => run.Hyperlink)
                    .FirstOrDefault(link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "mailbreakcolumnpage");
                Assert.NotNull(footerLink);
                Assert.Equal("mailto:footer@example.org", footerLink.Uri?.ToString());
                Assert.Equal("mail\vbreak\u000Ecolumn\fpage", GetHyperlinkDisplayText(ReadHyperlinkXml(footerLink)));
                Break[] footerBreaks = ReadHyperlinkXml(footerLink).Descendants<Break>().ToArray();
                Assert.Equal(3, footerBreaks.Length);
                Assert.Null(footerBreaks[0].Type);
                Assert.Equal(BreakValues.Column, footerBreaks[1].Type!.Value);
                Assert.Equal(BreakValues.Page, footerBreaks[2].Type!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterContentControlsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with controlled header footer");
                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];

                    WordHeader header = section.PageSetup.Header;
                    header.Edit(document, h => {
                        h.RemoveAllChildren<Paragraph>();
                        h.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC header content control" }),
                            new SdtContentBlock(
                                new BookmarkStart { Id = "65", Name = "HeaderContentControlBookmark" },
                                new Paragraph(new Run(new Text("HeaderControlledOne") { Space = SpaceProcessingModeValues.Preserve })),
                                new SdtBlock(
                                    new SdtProperties(new SdtAlias { Val = "Legacy DOC nested header content control" }),
                                    new SdtContentBlock(
                                        new BookmarkEnd { Id = "65" },
                                        new Paragraph(new Run(new Text("HeaderControlledTwo") { Space = SpaceProcessingModeValues.Preserve })))))));
                    });

                    WordFooter footer = section.PageSetup.Footer;
                    footer.Edit(document, f => {
                        f.RemoveAllChildren<Paragraph>();
                        f.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC footer content control" }),
                            new SdtContentBlock(
                                new Paragraph(new Run(new Text("FooterControlledOne") { Space = SpaceProcessingModeValues.Preserve })),
                                new SdtBlock(
                                    new SdtProperties(new SdtAlias { Val = "Legacy DOC nested footer content control" }),
                                    new SdtContentBlock(new Paragraph(new Run(new Text("FooterControlledTwo") { Space = SpaceProcessingModeValues.Preserve })))))));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "HeaderContentControlBookmark");

                WordParagraph firstHeaderParagraph = AssertSingleParagraphWithBookmarkStart(reloadedSection.PageSetup.Header.Paragraphs, "HeaderContentControlBookmark");
                WordParagraph secondHeaderParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedSection.PageSetup.Header.Paragraphs,
                    AssertBookmarkStartId(firstHeaderParagraph, "HeaderContentControlBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstHeaderParagraph, secondHeaderParagraph, "HeaderContentControlBookmark", "HeaderControlledOne", "HeaderControlledTwo");

                IReadOnlyList<WordParagraph> footerParagraphs = reloadedSection.PageSetup.Footer.Paragraphs;
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == "FooterControlledOne");
                Assert.Contains(footerParagraphs, paragraph => paragraph.Text == "FooterControlledTwo");
                Assert.Empty(WordPartXml.Headers(reloaded).SelectMany(part => part.Descendants<SdtBlock>()));
                Assert.Empty(WordPartXml.Footers(reloaded).SelectMany(part => part.Descendants<SdtBlock>()));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteExternalHyperlinksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with linked notes");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote ").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.AddHyperlink("site", new Uri("https://officeimo.net/footnote"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footnoteBody.Hyperlink!.ElementNode, h => {
                        h.Append(new Run(new TabChar()));
                        h.Append(new Run(new Text("tab") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new CarriageReturn()));
                        h.Append(new Run(new Text("return") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new Break { Type = BreakValues.Page }));
                        h.Append(new Run(new Text("page") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote ").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.AddHyperlink("mail", new Uri("mailto:endnote@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, endnoteBody.Hyperlink!.ElementNode, h => {
                        h.Append(new Run(new Break()));
                        h.Append(new Run(new Text("break") { Space = SpaceProcessingModeValues.Preserve }));
                        h.Append(new Run(new CarriageReturn()));
                        h.Append(new Run(new Text("return") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Equal("Body with linked notes", Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                IReadOnlyList<WordParagraph> footnoteRuns = footnote.Paragraphs!;
                string footnoteText = string.Concat(footnoteRuns.Select(GetNoteRunText));
                Assert.Equal(" footnote site\ttab\vreturn\fpage", footnoteText);
                Assert.DoesNotContain("HYPERLINK", footnoteText, StringComparison.Ordinal);
                WordHyperlink? footnoteLink = footnoteRuns
                    .Where(run => run.IsHyperlink)
                    .Select(run => run.Hyperlink)
                    .FirstOrDefault(link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "sitetabreturnpage");
                Assert.NotNull(footnoteLink);
                Assert.Equal("https://officeimo.net/footnote", footnoteLink.Uri?.ToString());
                Assert.Single(ReadHyperlinkXml(footnoteLink).Descendants<TabChar>());
                Break[] footnoteBreaks = ReadHyperlinkXml(footnoteLink).Descendants<Break>().ToArray();
                Assert.Equal(2, footnoteBreaks.Length);
                Assert.Null(footnoteBreaks[0].Type);
                Assert.Equal(BreakValues.Page, footnoteBreaks[1].Type!.Value);

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                IReadOnlyList<WordParagraph> endnoteRuns = endnote.Paragraphs!;
                string endnoteText = string.Concat(endnoteRuns.Select(GetNoteRunText));
                Assert.Equal(" endnote mail\vbreak\vreturn", endnoteText);
                Assert.DoesNotContain("HYPERLINK", endnoteText, StringComparison.Ordinal);
                WordHyperlink? endnoteLink = endnoteRuns
                    .Where(run => run.IsHyperlink)
                    .Select(run => run.Hyperlink)
                    .FirstOrDefault(link => GetHyperlinkText(ReadHyperlinkXml(link!)) == "mailbreakreturn");
                Assert.NotNull(endnoteLink);
                Assert.Equal("mailto:endnote@example.org", endnoteLink.Uri?.ToString());
                Break[] endnoteBreaks = ReadHyperlinkXml(endnoteLink).Descendants<Break>().ToArray();
                Assert.Equal(2, endnoteBreaks.Length);
                Assert.All(endnoteBreaks, item => Assert.Null(item.Type));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteContentControlsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with controlled notes");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("FootnoteContentOne") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordPartXml.EditFootnotes(document, footnotes => {
                        Footnote sourceFootnote = footnotes
                            .Elements<Footnote>()
                            .Single(note => note.Id?.Value == footnoteReference.FootNote!.ReferenceId);
                        sourceFootnote.RemoveAllChildren<Paragraph>();
                        sourceFootnote.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC footnote content control" }),
                            new SdtContentBlock(
                                (Paragraph)footnoteBody.Xml().CloneNode(true),
                                new SdtBlock(
                                    new SdtProperties(new SdtAlias { Val = "Legacy DOC nested footnote content control" }),
                                    new SdtContentBlock(new Paragraph(new Run(new Text("FootnoteContentNested") { Space = SpaceProcessingModeValues.Preserve })))),
                                new Paragraph(new Run(new Text("FootnoteContentTwo") { Space = SpaceProcessingModeValues.Preserve })))));
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("EndnoteContentOne") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordPartXml.EditEndnotes(document, endnotes => {
                        Endnote sourceEndnote = endnotes
                            .Elements<Endnote>()
                            .Single(note => note.Id?.Value == endnoteReference.EndNote!.ReferenceId);
                        sourceEndnote.RemoveAllChildren<Paragraph>();
                        sourceEndnote.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC endnote content control" }),
                            new SdtContentBlock(
                                (Paragraph)endnoteBody.Xml().CloneNode(true),
                                new SdtBlock(
                                    new SdtProperties(new SdtAlias { Val = "Legacy DOC nested endnote content control" }),
                                    new SdtContentBlock(new Paragraph(new Run(new Text("EndnoteContentNested") { Space = SpaceProcessingModeValues.Preserve })))),
                                new Paragraph(new Run(new Text("EndnoteContentTwo") { Space = SpaceProcessingModeValues.Preserve })))));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Equal("Body with controlled notes", Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                string footnoteText = string.Concat(footnote.Paragraphs!.Select(GetNoteRunText));
                Assert.Equal(" FootnoteContentOneFootnoteContentNestedFootnoteContentTwo", footnoteText);
                Assert.Empty(WordPartXml.Footnotes(reloaded)!.Descendants<SdtBlock>());

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                string endnoteText = string.Concat(endnote.Paragraphs!.Select(GetNoteRunText));
                Assert.Equal(" EndnoteContentOneEndnoteContentNestedEndnoteContentTwo", endnoteText);
                Assert.Empty(WordPartXml.Endnotes(reloaded)!.Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBookmarkOnlyNoteContentControlsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with bookmark-only note content controls");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote placeholder").Paragraph;
                    WordPartXml.EditFootnotes(document, footnotes => {
                        Footnote sourceFootnote = footnotes
                            .Elements<Footnote>()
                            .Single(note => note.Id?.Value == footnoteReference.FootNote!.ReferenceId);
                        sourceFootnote.RemoveAllChildren<Paragraph>();
                        sourceFootnote.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC footnote bookmark-only content control" }),
                            new SdtContentBlock(
                                new BookmarkStart { Id = "77", Name = "FootnoteBookmarkOnlyContentControl" },
                                new BookmarkEnd { Id = "77" },
                                new Paragraph(new Run(new Text("FootnoteAfterBookmark") { Space = SpaceProcessingModeValues.Preserve })))));
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote placeholder").Paragraph;
                    WordPartXml.EditEndnotes(document, endnotes => {
                        Endnote sourceEndnote = endnotes
                            .Elements<Endnote>()
                            .Single(note => note.Id?.Value == endnoteReference.EndNote!.ReferenceId);
                        sourceEndnote.RemoveAllChildren<Paragraph>();
                        sourceEndnote.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC endnote bookmark-only content control" }),
                            new SdtContentBlock(
                                new BookmarkStart { Id = "78", Name = "EndnoteBookmarkOnlyContentControl" },
                                new BookmarkEnd { Id = "78" },
                                new Paragraph(new Run(new Text("EndnoteAfterBookmark") { Space = SpaceProcessingModeValues.Preserve })))));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "FootnoteBookmarkOnlyContentControl");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EndnoteBookmarkOnlyContentControl");

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                WordParagraph footnoteParagraph = AssertSingleParagraphWithBookmarkStart(footnote.Paragraphs!, "FootnoteBookmarkOnlyContentControl");
                AssertLeadingZeroLengthBookmarkContent(footnoteParagraph, "FootnoteBookmarkOnlyContentControl", "FootnoteAfterBookmark", expectedPrefix: " ");

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                WordParagraph endnoteParagraph = AssertSingleParagraphWithBookmarkStart(endnote.Paragraphs!, "EndnoteBookmarkOnlyContentControl");
                AssertLeadingZeroLengthBookmarkContent(endnoteParagraph, "EndnoteBookmarkOnlyContentControl", "EndnoteAfterBookmark", expectedPrefix: " ");

                Assert.Empty(WordPartXml.Footnotes(reloaded)!.Descendants<SdtBlock>());
                Assert.Empty(WordPartXml.Endnotes(reloaded)!.Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocInlineContentControlsAcrossStoriesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph bodyParagraph = document.AddParagraph(string.Empty);
                    bodyParagraph.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(CreateInlineContentControl(
                            "Legacy DOC body inline content control",
                            new BookmarkStart { Id = "91", Name = "BodyInlineContentControlBookmark" },
                            CreateTextRun("BodyInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested body inline content control", CreateTextRun("BodyInlineNested")),
                            CreateTextRun("BodyInlineTwo"),
                            new BookmarkEnd { Id = "91" }));
                    });

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordTableCell cell = table.Rows[0].Cells[0];
                    cell.Edit(c => {
                        c.RemoveAllChildren<Paragraph>();
                        c.Append(new Paragraph(CreateInlineContentControl(
                            "Legacy DOC table cell inline content control",
                            CreateTextRun("CellInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested table cell inline content control", CreateTextRun("CellInlineNested")),
                            CreateTextRun("CellInlineTwo"))));
                    });

                    _ = document.PageSetup.Header;
                    WordSection section = document.Sections[0];
                    WordHeader header = section.PageSetup.Header;
                    header.Edit(document, h => {
                        h.RemoveAllChildren<Paragraph>();
                        h.Append(new Paragraph(CreateInlineContentControl(
                            "Legacy DOC header inline content control",
                            CreateTextRun("HeaderInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested header inline content control", CreateTextRun("HeaderInlineNested")),
                            CreateTextRun("HeaderInlineTwo"))));
                    });

                    WordFooter footer = section.PageSetup.Footer;
                    footer.Edit(document, f => {
                        f.RemoveAllChildren<Paragraph>();
                        f.Append(new Paragraph(CreateInlineContentControl(
                            "Legacy DOC footer inline content control",
                            CreateTextRun("FooterInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested footer inline content control", CreateTextRun("FooterInlineNested")),
                            CreateTextRun("FooterInlineTwo"))));
                    });

                    WordParagraph noteReferences = document.AddParagraph("Body with inline controlled notes");
                    WordParagraph footnoteReference = noteReferences.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(CreateInlineContentControl(
                            "Legacy DOC footnote inline content control",
                            CreateTextRun("FootnoteInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested footnote inline content control", CreateTextRun("FootnoteInlineNested")),
                            CreateTextRun("FootnoteInlineTwo")));
                    });

                    WordParagraph endnoteReference = noteReferences.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(CreateInlineContentControl(
                            "Legacy DOC endnote inline content control",
                            CreateTextRun("EndnoteInlineOne"),
                            CreateInlineContentControl("Legacy DOC nested endnote inline content control", CreateTextRun("EndnoteInlineNested")),
                            CreateTextRun("EndnoteInlineTwo")));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "BodyInlineContentControlBookmark");
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Text == "BodyInlineOneBodyInlineNestedBodyInlineTwo");

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell reloadedCell = Assert.Single(reloadedTable.Rows[0].Cells);
                Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "CellInlineOneCellInlineNestedCellInlineTwo");

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Contains(reloadedSection.PageSetup.Header.Paragraphs, paragraph => paragraph.Text == "HeaderInlineOneHeaderInlineNestedHeaderInlineTwo");
                Assert.Contains(reloadedSection.PageSetup.Footer.Paragraphs, paragraph => paragraph.Text == "FooterInlineOneFooterInlineNestedFooterInlineTwo");

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                Assert.Equal(" FootnoteInlineOneFootnoteInlineNestedFootnoteInlineTwo", string.Concat(footnote.Paragraphs!.Select(GetNoteRunText)));
                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                Assert.Equal(" EndnoteInlineOneEndnoteInlineNestedEndnoteInlineTwo", string.Concat(endnote.Paragraphs!.Select(GetNoteRunText)));

                Assert.Empty(WordPartXml.Document(reloaded).Descendants<SdtRun>());
                Assert.Empty(WordPartXml.Headers(reloaded).SelectMany(part => part.Descendants<SdtRun>()));
                Assert.Empty(WordPartXml.Footers(reloaded).SelectMany(part => part.Descendants<SdtRun>()));
                Assert.Empty(WordPartXml.Footnotes(reloaded)!.Descendants<SdtRun>());
                Assert.Empty(WordPartXml.Endnotes(reloaded)!.Descendants<SdtRun>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with bookmarked notes");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "71", Name = "FootnoteBookmark" },
                            new Run(new Text("FootnoteMarked") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "71" });
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "72", Name = "EndnoteBookmark" },
                            new Run(new Text("EndnoteMarked") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "72" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "FootnoteBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EndnoteBookmark");

                WordParagraph reloadedFootnoteParagraph = Assert.Single(
                    Assert.Single(reloaded.FootNotes).Paragraphs!,
                    paragraph => paragraph.Bookmark?.Name == "FootnoteBookmark");
                Assert.Equal(" FootnoteMarked", reloadedFootnoteParagraph.Xml().InnerText);
                AssertNoteBookmarkContent(reloadedFootnoteParagraph, "FootnoteBookmark", "FootnoteMarked", expectedPrefix: " ");

                WordParagraph reloadedEndnoteParagraph = Assert.Single(
                    Assert.Single(reloaded.EndNotes).Paragraphs!,
                    paragraph => paragraph.Bookmark?.Name == "EndnoteBookmark");
                Assert.Equal(" EndnoteMarked", reloadedEndnoteParagraph.Xml().InnerText);
                AssertNoteBookmarkContent(reloadedEndnoteParagraph, "EndnoteBookmark", "EndnoteMarked", expectedPrefix: " ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteCrossParagraphBookmarkRangesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with cross bookmarked notes");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph firstFootnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    firstFootnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "73", Name = "FootnoteCrossBookmark" },
                            new Run(new Text("FootnoteFirst") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordParagraph secondFootnoteBody = firstFootnoteBody.AddParagraph();
                    secondFootnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new Run(new Text("FootnoteSecond") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "73" });
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph firstEndnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    firstEndnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new BookmarkStart { Id = "74", Name = "EndnoteCrossBookmark" },
                            new Run(new Text("EndnoteFirst") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordParagraph secondEndnoteBody = firstEndnoteBody.AddParagraph();
                    secondEndnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(
                            new Run(new Text("EndnoteSecond") { Space = SpaceProcessingModeValues.Preserve }),
                            new BookmarkEnd { Id = "74" });
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "FootnoteCrossBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EndnoteCrossBookmark");

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                WordParagraph firstFootnoteParagraph = AssertSingleParagraphWithBookmarkStart(footnote.Paragraphs!, "FootnoteCrossBookmark");
                WordParagraph secondFootnoteParagraph = AssertSingleParagraphWithBookmarkEnd(
                    footnote.Paragraphs!,
                    AssertBookmarkStartId(firstFootnoteParagraph, "FootnoteCrossBookmark"));
                AssertCrossParagraphBookmarkContent(firstFootnoteParagraph, secondFootnoteParagraph, "FootnoteCrossBookmark", "FootnoteFirst", "FootnoteSecond", expectedPrefix: " ");

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                WordParagraph firstEndnoteParagraph = AssertSingleParagraphWithBookmarkStart(endnote.Paragraphs!, "EndnoteCrossBookmark");
                WordParagraph secondEndnoteParagraph = AssertSingleParagraphWithBookmarkEnd(
                    endnote.Paragraphs!,
                    AssertBookmarkStartId(firstEndnoteParagraph, "EndnoteCrossBookmark"));
                AssertCrossParagraphBookmarkContent(firstEndnoteParagraph, secondEndnoteParagraph, "EndnoteCrossBookmark", "EndnoteFirst", "EndnoteSecond", expectedPrefix: " ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteLevelBookmarkBoundariesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with note level bookmarks");

                    WordParagraph footnoteReference = paragraph.AddFootNote("footnote placeholder").Paragraph;
                    WordParagraph firstFootnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    firstFootnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("FootnoteFirst") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordParagraph secondFootnoteBody = firstFootnoteBody.AddParagraph();
                    secondFootnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("FootnoteSecond") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordPartXml.EditFootnotes(document, footnotes => {
                        Footnote footnote = footnotes
                            .Elements<Footnote>()
                            .Single(note => note.Id?.Value == footnoteReference.FootNote!.ReferenceId);
                        footnote.InsertBefore(new BookmarkStart { Id = "75", Name = "FootnoteLevelBookmark" }, footnote.Elements<Paragraph>().Single(item => item.InnerText == "FootnoteFirst"));
                        footnote.InsertBefore(new BookmarkEnd { Id = "75" }, footnote.Elements<Paragraph>().Single(item => item.InnerText == "FootnoteSecond"));
                    });

                    WordParagraph endnoteReference = paragraph.AddEndNote("endnote placeholder").Paragraph;
                    WordParagraph firstEndnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    firstEndnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("EndnoteFirst") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordParagraph secondEndnoteBody = firstEndnoteBody.AddParagraph();
                    secondEndnoteBody.Edit(p => {
                        p.RemoveAllChildren<Run>();
                        p.Append(new Run(new Text("EndnoteSecond") { Space = SpaceProcessingModeValues.Preserve }));
                    });
                    WordPartXml.EditEndnotes(document, endnotes => {
                        Endnote endnote = endnotes
                            .Elements<Endnote>()
                            .Single(note => note.Id?.Value == endnoteReference.EndNote!.ReferenceId);
                        endnote.InsertBefore(new BookmarkStart { Id = "76", Name = "EndnoteLevelBookmark" }, endnote.Elements<Paragraph>().Single(item => item.InnerText == "EndnoteFirst"));
                        endnote.InsertBefore(new BookmarkEnd { Id = "76" }, endnote.Elements<Paragraph>().Single(item => item.InnerText == "EndnoteSecond"));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "FootnoteLevelBookmark");
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "EndnoteLevelBookmark");

                WordFootNote reloadedFootnote = Assert.Single(reloaded.FootNotes);
                WordParagraph firstReloadedFootnoteParagraph = AssertSingleParagraphWithBookmarkStart(reloadedFootnote.Paragraphs!, "FootnoteLevelBookmark");
                WordParagraph secondReloadedFootnoteParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedFootnote.Paragraphs!,
                    AssertBookmarkStartId(firstReloadedFootnoteParagraph, "FootnoteLevelBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstReloadedFootnoteParagraph, secondReloadedFootnoteParagraph, "FootnoteLevelBookmark", "FootnoteFirst", "FootnoteSecond", expectedPrefix: " ");

                WordEndNote reloadedEndnote = Assert.Single(reloaded.EndNotes);
                WordParagraph firstReloadedEndnoteParagraph = AssertSingleParagraphWithBookmarkStart(reloadedEndnote.Paragraphs!, "EndnoteLevelBookmark");
                WordParagraph secondReloadedEndnoteParagraph = AssertSingleParagraphWithBookmarkEnd(
                    reloadedEndnote.Paragraphs!,
                    AssertBookmarkStartId(firstReloadedEndnoteParagraph, "EndnoteLevelBookmark"));
                AssertParagraphBoundaryBookmarkContent(firstReloadedEndnoteParagraph, secondReloadedEndnoteParagraph, "EndnoteLevelBookmark", "EndnoteFirst", "EndnoteSecond", expectedPrefix: " ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFormattedHeaderFooterRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with formatted header footer";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph(bodyText);
                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph();
                    header.AddText("plain ");
                    header.AddText("bold ").Bold();
                    header.AddText("italic").Italic();

                    WordParagraph footer = section.PageSetup.Footer.AddParagraph();
                    footer.AddText("plain ");
                    footer.AddText("bold ").Bold();
                    footer.AddText("italic").Italic();

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
                int ccpHdd = BitConverter.ToInt32(wordDocumentStream, 0x54);
                int fcPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCA);
                int lcbPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCE);
                int fcPlcfHdd = BitConverter.ToInt32(wordDocumentStream, 0xF2);
                int lcbPlcfHdd = BitConverter.ToInt32(wordDocumentStream, 0xF6);
                string formattedStory = "plain bold italic\r\r";
                int headerStart = ccpText;
                int footerStart = headerStart + formattedStory.Length;

                Assert.Equal(bodyText.Length + 1, ccpText);
                Assert.Equal((formattedStory.Length * 2) + 1, ccpHdd);
                Assert.Equal(20, lcbPlcfSed);
                Assert.Equal(0, BitConverter.ToInt32(tableStream, fcPlcfSed));
                Assert.Equal(ccpText, BitConverter.ToInt32(tableStream, fcPlcfSed + 4));
                int defaultSectionOffset = BitConverter.ToInt32(tableStream, fcPlcfSed + 10);
                Assert.InRange(defaultSectionOffset, 512, wordDocumentStream.Length - 2);
                Assert.Equal(0, BitConverter.ToUInt16(wordDocumentStream, defaultSectionOffset));
                Assert.Equal(ccpHdd - 1, BitConverter.ToInt32(tableStream, fcPlcfHdd + lcbPlcfHdd - 8));
                Assert.Equal(ccpHdd + 1, BitConverter.ToInt32(tableStream, fcPlcfHdd + lcbPlcfHdd - 4));
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, headerStart + "plain ".Length, "bold ".Length, 0x0835, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, headerStart + "plain bold ".Length, "italic".Length, 0x0836, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, footerStart + "plain ".Length, "bold ".Length, 0x0835, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, footerStart + "plain bold ".Length, "italic".Length, 0x0836, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                AssertFormattedHeaderFooterRuns(reloadedSection.PageSetup.Header.Paragraphs);
                AssertFormattedHeaderFooterRuns(reloadedSection.PageSetup.Footer.Paragraphs);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterTabsAndBreaksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with header footer tabs and breaks";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph(bodyText);
                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph();
                    header.AddText("Left");
                    header.AddTab();
                    header.AddText("Right");
                    header.AddBreak();
                    header.AddText("Next");
                    header.Edit(p => p.Append(new Run(new CarriageReturn())));
                    header.AddText("Return");
                    header.AddBreak(WordBreakType.Column);
                    header.AddText("Column");
                    header.AddBreak(WordBreakType.Page);
                    header.AddText("Page");

                    WordParagraph footer = section.PageSetup.Footer.AddParagraph();
                    footer.AddText("Left");
                    footer.AddTab();
                    footer.AddText("Right");
                    footer.AddBreak();
                    footer.AddText("Next");
                    footer.Edit(p => p.Append(new Run(new CarriageReturn())));
                    footer.AddText("Return");
                    footer.AddBreak(WordBreakType.Column);
                    footer.AddText("Column");
                    footer.AddBreak(WordBreakType.Page);
                    footer.AddText("Page");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                AssertHeaderFooterTabsAndBreaks(reloadedSection.PageSetup.Header.Paragraphs);
                AssertHeaderFooterTabsAndBreaks(reloadedSection.PageSetup.Footer.Paragraphs);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderFooterParagraphFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with formatted header footer paragraphs");
                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Formatted header");
                    header.Alignment = WordParagraphAlignment.Center;
                    header.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
                    header.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
                    header.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1.5);
                    header.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
                    header.IndentationAfter = global::OfficeIMO.OfficeLength.Points(18D);
                    header.IndentationFirstLine = global::OfficeIMO.OfficeLength.Points(12D);

                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Formatted footer");
                    footer.Alignment = WordParagraphAlignment.Right;
                    footer.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
                    footer.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
                    footer.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1.5);
                    footer.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
                    footer.IndentationAfter = global::OfficeIMO.OfficeLength.Points(18D);
                    footer.IndentationFirstLine = global::OfficeIMO.OfficeLength.Points(12D);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph headerParagraph = Assert.Single(reloadedSection.PageSetup.Header.Paragraphs);
                WordParagraph footerParagraph = Assert.Single(reloadedSection.PageSetup.Footer.Paragraphs);
                Assert.Equal("Formatted header", headerParagraph.Text);
                Assert.Equal("Formatted footer", footerParagraph.Text);
                AssertHeaderFooterParagraphFormatting(headerParagraph, WordParagraphAlignment.Center);
                AssertHeaderFooterParagraphFormatting(footerParagraph, WordParagraphAlignment.Right);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSimpleFootnotesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with native note");
                    paragraph.AddFootNote("Native footnote");

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
                int ccpFtn = BitConverter.ToInt32(wordDocumentStream, 0x50);
                int fcPlcffndRef = BitConverter.ToInt32(wordDocumentStream, 0xAA);
                int lcbPlcffndRef = BitConverter.ToInt32(wordDocumentStream, 0xAE);
                int fcPlcffndTxt = BitConverter.ToInt32(wordDocumentStream, 0xB2);
                int lcbPlcffndTxt = BitConverter.ToInt32(wordDocumentStream, 0xB6);
                Assert.Equal("Body with native note".Length + 2, ccpText);
                Assert.Equal("Native footnote".Length + 4, ccpFtn);
                Assert.Equal(13, BitConverter.ToInt32(wordDocumentStream, 0x54));
                Assert.Equal(10, lcbPlcffndRef);
                Assert.Equal(12, lcbPlcffndTxt);
                Assert.Equal("Body with native note".Length, BitConverter.ToInt32(tableStream, fcPlcffndRef));
                Assert.Equal(ccpText + ccpFtn + BitConverter.ToInt32(wordDocumentStream, 0x54) + 1, BitConverter.ToInt32(tableStream, fcPlcffndRef + 4));
                Assert.Equal(0, BitConverter.ToInt32(tableStream, fcPlcffndTxt));
                Assert.Equal(ccpFtn - 1, BitConverter.ToInt32(tableStream, fcPlcffndTxt + 4));
                Assert.Equal(ccpFtn + 2, BitConverter.ToInt32(tableStream, fcPlcffndTxt + 8));

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Body with native note", Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                Assert.Equal(" Native footnote", footnote.Paragraphs![1].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFormattedFootnoteRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Zażółć body with formatted footnote";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph reference = paragraph.AddFootNote("plain ").Paragraph;
                    WordParagraph noteBody = reference.FootNote!.Paragraphs![1];
                    noteBody.AddText("bold ").Bold();
                    noteBody.AddText("italic").Italic();

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
                int ccpFtn = BitConverter.ToInt32(wordDocumentStream, 0x50);
                int boldStart = ccpText + 2 + "plain ".Length;
                int italicStart = boldStart + "bold ".Length;

                Assert.Equal(bodyText.Length + 2, ccpText);
                Assert.Equal("plain bold italic".Length + 4, ccpFtn);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, boldStart, "bold ".Length, 0x0835, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, italicStart, "italic".Length, 0x0836, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                AssertFormattedNoteRuns(footnote.Paragraphs!, expectedPrefix: " ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSimpleEndnotesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with native endnote");
                    paragraph.AddEndNote("Native endnote");

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
                int ccpHdd = BitConverter.ToInt32(wordDocumentStream, 0x54);
                int ccpEdn = BitConverter.ToInt32(wordDocumentStream, 0x60);
                int fcPlcfendRef = BitConverter.ToInt32(wordDocumentStream, 0x20A);
                int lcbPlcfendRef = BitConverter.ToInt32(wordDocumentStream, 0x20E);
                int fcPlcfendTxt = BitConverter.ToInt32(wordDocumentStream, 0x212);
                int lcbPlcfendTxt = BitConverter.ToInt32(wordDocumentStream, 0x216);
                Assert.Equal("Body with native endnote".Length + 2, ccpText);
                Assert.Equal("Native endnote".Length + 4, ccpEdn);
                Assert.Equal(13, ccpHdd);
                Assert.Equal(10, lcbPlcfendRef);
                Assert.Equal(12, lcbPlcfendTxt);
                Assert.Equal("Body with native endnote".Length, BitConverter.ToInt32(tableStream, fcPlcfendRef));
                Assert.Equal(ccpText + ccpHdd + ccpEdn + 1, BitConverter.ToInt32(tableStream, fcPlcfendRef + 4));
                Assert.Equal(0, BitConverter.ToInt32(tableStream, fcPlcfendTxt));
                Assert.Equal(ccpEdn - 1, BitConverter.ToInt32(tableStream, fcPlcfendTxt + 4));
                Assert.Equal(ccpEdn + 2, BitConverter.ToInt32(tableStream, fcPlcfendTxt + 8));

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Body with native endnote", Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                Assert.Equal(" Native endnote", endnote.Paragraphs![1].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNotePageFieldsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with note page fields");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote page ").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Footnote page ");
                    footnoteBody.AddPageNumber(includeTotalPages: true);
                    footnoteBody.AddText(" done");

                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote page ").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Endnote page ");
                    endnoteBody.AddPageNumber(includeTotalPages: true);
                    endnoteBody.AddText(" done");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                AssertNotePageFields(Assert.Single(reloaded.FootNotes).Paragraphs!, " Footnote page ");
                AssertNotePageFields(Assert.Single(reloaded.EndNotes).Paragraphs!, " Endnote page ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteComplexPageFieldsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body with note complex page fields");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote page ").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Footnote page ");
                    footnoteBody.AddField(WordFieldType.Page, advanced: true);
                    footnoteBody.AddText(" of ");
                    footnoteBody.AddField(WordFieldType.NumPages, advanced: true);
                    footnoteBody.AddText(" done");

                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote page ").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Endnote page ");
                    endnoteBody.AddField(WordFieldType.Page, advanced: true);
                    endnoteBody.AddText(" of ");
                    endnoteBody.AddField(WordFieldType.NumPages, advanced: true);
                    endnoteBody.AddText(" done");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                string wordDocumentAscii = Encoding.ASCII.GetString(wordDocumentStream);
                Assert.Contains("PAGE", wordDocumentAscii);
                Assert.Contains("NUMPAGES", wordDocumentAscii);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                AssertNotePageFields(Assert.Single(reloaded.FootNotes).Paragraphs!, " Footnote page ");
                AssertNotePageFields(Assert.Single(reloaded.EndNotes).Paragraphs!, " Endnote page ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFormattedEndnoteRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Zażółć body with formatted endnote";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph reference = paragraph.AddEndNote("plain ").Paragraph;
                    WordParagraph noteBody = reference.EndNote!.Paragraphs![1];
                    noteBody.AddText("bold ").Bold();
                    noteBody.AddText("italic").Italic();

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
                int ccpHdd = BitConverter.ToInt32(wordDocumentStream, 0x54);
                int ccpEdn = BitConverter.ToInt32(wordDocumentStream, 0x60);
                int endnoteStart = ccpText + ccpHdd;
                int boldStart = endnoteStart + 2 + "plain ".Length;
                int italicStart = boldStart + "bold ".Length;

                Assert.Equal(bodyText.Length + 2, ccpText);
                Assert.Equal(13, ccpHdd);
                Assert.Equal("plain bold italic".Length + 4, ccpEdn);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, boldStart, "bold ".Length, 0x0835, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, italicStart, "italic".Length, 0x0836, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                AssertFormattedNoteRuns(endnote.Paragraphs!, expectedPrefix: " ");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFormattedNoteParagraphsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with paragraph-formatted notes";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph footnoteReference = paragraph.AddFootNote("Centered footnote").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Centered footnote");
                    ApplyNoteParagraphFormatting(footnoteBody, WordParagraphAlignment.Center);

                    WordParagraph endnoteReference = paragraph.AddEndNote("Right endnote").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Right endnote");
                    ApplyNoteParagraphFormatting(endnoteBody, WordParagraphAlignment.Right);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                AssertNoteParagraphFormatting(footnote.Paragraphs!, " Centered footnote", WordParagraphAlignment.Center);
                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                AssertNoteParagraphFormatting(endnote.Paragraphs!, " Right endnote", WordParagraphAlignment.Right);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteEmptyParagraphsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with empty note paragraphs";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote first").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Footnote first");
                    WordParagraph footnoteEmpty = footnoteBody.AddParagraph();
                    footnoteEmpty.AddParagraph("Footnote last");

                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote first").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Endnote first");
                    WordParagraph endnoteEmpty = endnoteBody.AddParagraph();
                    endnoteEmpty.AddParagraph("Endnote last");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                Assert.Equal(" Footnote first", footnote.Paragraphs![1].Text);
                Assert.Equal(string.Empty, footnote.Paragraphs[2].Text);
                Assert.Equal("Footnote last", footnote.Paragraphs[3].Text);

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                Assert.Equal(" Endnote first", endnote.Paragraphs![1].Text);
                Assert.Equal(string.Empty, endnote.Paragraphs[2].Text);
                Assert.Equal("Endnote last", endnote.Paragraphs[3].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteBreaksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with note breaks";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote first").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Footnote first");
                    footnoteBody.AddBreak();
                    footnoteBody.AddText("Footnote second");
                    footnoteBody.Edit(p => p.Append(new Run(new CarriageReturn())));
                    footnoteBody.AddText("Footnote return");
                    footnoteBody.AddBreak(WordBreakType.Column);
                    footnoteBody.AddText("Footnote column");

                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote first").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Endnote first");
                    endnoteBody.AddBreak();
                    endnoteBody.AddText("Endnote second");
                    endnoteBody.Edit(p => p.Append(new Run(new CarriageReturn())));
                    endnoteBody.AddText("Endnote return");
                    endnoteBody.AddBreak(WordBreakType.Column);
                    endnoteBody.AddText("Endnote column");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                AssertNoteTextWrappingCarriageReturnAndColumnBreaks(Assert.Single(reloaded.FootNotes).Paragraphs![1], " Footnote first", "Footnote second", "Footnote return", "Footnote column");
                AssertNoteTextWrappingCarriageReturnAndColumnBreaks(Assert.Single(reloaded.EndNotes).Paragraphs![1], " Endnote first", "Endnote second", "Endnote return", "Endnote column");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNotePageBreaksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string bodyText = "Body with note page breaks";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(bodyText);
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote first").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Footnote first");
                    footnoteBody.AddBreak(WordBreakType.Page);
                    footnoteBody.AddText("Footnote page");

                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote first").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Endnote first");
                    endnoteBody.AddBreak(WordBreakType.Page);
                    endnoteBody.AddText("Endnote page");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(bodyText, Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text)).Text);
                AssertNotePageBreak(Assert.Single(reloaded.FootNotes).Paragraphs![1], " Footnote first", "Footnote page");
                AssertNotePageBreak(Assert.Single(reloaded.EndNotes).Paragraphs![1], " Endnote first", "Endnote page");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFirstAndEvenHeaderFooterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Variant body");
                    WordSection section = document.Sections[0];
                    section.PageSetup.Header.AddParagraph("Default header");
                    section.PageSetup.Footer.AddParagraph("Default footer");
                    section.PageSetup.FirstPageHeader.AddParagraph("First header");
                    section.PageSetup.FirstPageFooter.AddParagraph("First footer");
                    section.PageSetup.EvenPageHeader.AddParagraph("Even header");
                    section.PageSetup.EvenPageFooter.AddParagraph("Even footer");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0x54) > 0);
                Assert.Equal(56, BitConverter.ToInt32(wordDocumentStream, 0xF6));
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x300A, 1);
                int fcDop = BitConverter.ToInt32(wordDocumentStream, 0x192);
                int lcbDop = BitConverter.ToInt32(wordDocumentStream, 0x196);
                Assert.True(fcDop > 0);
                Assert.Equal(500, lcbDop);
                Assert.Equal(1, BitConverter.ToUInt16(tableStream, fcDop) & 0x0001);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.True(reloaded.PageSetup.DifferentFirstPage);
                Assert.True(reloaded.PageSetup.DifferentOddAndEvenPages);
                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Equal("Variant body", Assert.Single(reloadedSection.Paragraphs).Text);
                Assert.Equal("Default header", Assert.Single(reloadedSection.PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Default footer", Assert.Single(reloadedSection.PageSetup.Footer.Paragraphs).Text);
                Assert.Equal("First header", Assert.Single(reloadedSection.PageSetup.FirstPageHeader.Paragraphs).Text);
                Assert.Equal("First footer", Assert.Single(reloadedSection.PageSetup.FirstPageFooter.Paragraphs).Text);
                Assert.Equal("Even header", Assert.Single(reloadedSection.PageSetup.EvenPageHeader.Paragraphs).Text);
                Assert.Equal("Even footer", Assert.Single(reloadedSection.PageSetup.EvenPageFooter.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocMultiSectionDefaultHeaderFooterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("First body");
                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.AddParagraph("Second body");

                    foreach (WordSection section in document.Sections) {
                        WordPartXml.EditSectionProperties(section, properties => {
                            foreach (HeaderReference headerReference in properties.Elements<HeaderReference>().ToList()) {
                                headerReference.Remove();
                            }

                            foreach (FooterReference footerReference in properties.Elements<FooterReference>().ToList()) {
                                footerReference.Remove();
                            }
                        });
                    }

                    document.Sections[0].PageSetup.Header.AddParagraph("First header");
                    document.Sections[0].PageSetup.Footer.AddParagraph("First footer");
                    secondSection.PageSetup.Header.AddParagraph("Second header");
                    secondSection.PageSetup.Footer.AddParagraph("Second footer");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0x54) > 0);
                Assert.Equal(80, BitConverter.ToInt32(wordDocumentStream, 0xF6));

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("First body", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Second body", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal("First header", Assert.Single(reloaded.Sections[0].PageSetup.Header.Paragraphs).Text);
                Assert.Equal("First footer", Assert.Single(reloaded.Sections[0].PageSetup.Footer.Paragraphs).Text);
                Assert.Equal("Second header", Assert.Single(reloaded.Sections[1].PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Second footer", Assert.Single(reloaded.Sections[1].PageSetup.Footer.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_PreservesInheritedMultiSectionHeaderFooterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("First inherited body");
                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.AddParagraph("Second inherited body");

                    document.Sections[0].PageSetup.Header.AddParagraph("Inherited header");
                    document.Sections[0].PageSetup.Footer.AddParagraph("Inherited footer");

                    WordPartXml.EditSectionProperties(secondSection, properties => {
                        foreach (HeaderReference headerReference in properties.Elements<HeaderReference>().ToList()) {
                            headerReference.Remove();
                        }

                        foreach (FooterReference footerReference in properties.Elements<FooterReference>().ToList()) {
                            footerReference.Remove();
                        }
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Inherited header", Assert.Single(reloaded.Sections[0].PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Inherited footer", Assert.Single(reloaded.Sections[0].PageSetup.Footer.Paragraphs).Text);
                Assert.Equal("Inherited header", Assert.Single(reloaded.Sections[1].PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Inherited footer", Assert.Single(reloaded.Sections[1].PageSetup.Footer.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_PreservesExplicitEmptyMultiSectionHeaderFooterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("First clear body");
                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.AddParagraph("Second clear body");

                    document.Sections[0].PageSetup.Header.AddParagraph("Inherited header");
                    document.Sections[0].PageSetup.Footer.AddParagraph("Inherited footer");

                    WordHeader emptyHeader = secondSection.PageSetup.Header;
                    emptyHeader.Edit(document, h => h.RemoveAllChildren<Paragraph>());
                    WordFooter emptyFooter = secondSection.PageSetup.Footer;
                    emptyFooter.Edit(document, f => f.RemoveAllChildren<Paragraph>());

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Inherited header", Assert.Single(reloaded.Sections[0].PageSetup.Header.Paragraphs).Text);
                Assert.Equal("Inherited footer", Assert.Single(reloaded.Sections[0].PageSetup.Footer.Paragraphs).Text);

                IEnumerable<string> secondHeaderText = reloaded.Sections[1].PageSetup.GetHeader(OfficeHeaderFooterKind.Default)?.Paragraphs.Select(paragraph => paragraph.Text) ?? Enumerable.Empty<string>();
                IEnumerable<string> secondFooterText = reloaded.Sections[1].PageSetup.GetFooter(OfficeHeaderFooterKind.Default)?.Paragraphs.Select(paragraph => paragraph.Text) ?? Enumerable.Empty<string>();
                Assert.DoesNotContain("Inherited header", secondHeaderText);
                Assert.DoesNotContain("Inherited footer", secondFooterText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveCopy_PreservesCurrentAssociationAndCreatesLoadableCopy() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Initial SaveAs DOC paragraph");

                    document.SaveCopy(docPath);
                    using WordDocument savedDocument = WordDocument.Load(docPath);
                    Assert.True(savedDocument.SourceFormat == WordFileFormat.Doc);
                    Assert.Equal(docPath, savedDocument.FilePath);

                    savedDocument.AddParagraph("Saved again through returned document");
                    savedDocument.Save();
                }

                using WordDocument reloaded = WordDocument.Load(docPath);
                string[] paragraphs = reloaded.Paragraphs
                    .Select(paragraph => paragraph.Text)
                    .Where(text => !string.IsNullOrEmpty(text))
                    .ToArray();
                Assert.Contains("Initial SaveAs DOC paragraph", paragraphs);
                Assert.Contains("Saved again through returned document", paragraphs);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveStreamWithLegacyDocFormat_WritesNativeDocAndReloadsThroughLegacyReader() {
            using var stream = new MemoryStream();
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Native DOC stream");
                document.Save(stream,new OfficeIMO.Word.WordSaveOptions{Format=WordFileFormat.Doc});
            }

            byte[] bytes = stream.ToArray();
            Assert.True(bytes.Length > 512);
            Assert.Equal(0xD0, bytes[0]);
            Assert.Equal(0xCF, bytes[1]);
            Assert.Equal(0x11, bytes[2]);
            Assert.Equal(0xE0, bytes[3]);

            stream.Seek(0, SeekOrigin.Begin);
            using WordDocument reloaded = WordDocument.Load(stream);

            Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
            WordParagraph paragraph = Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
            Assert.Equal("Native DOC stream", paragraph.Text);
        }

        [Fact]
        public void Create_SaveOnDisposeWithoutAssociatedDestination_ThrowsImmediately() {
            ArgumentException exception = Assert.Throws<ArgumentException>(() => WordDocument.Create(options: new WordCreateOptions {
                PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose
            }));

            Assert.Contains("associated file path or writable stream", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void LegacyDoc_SaveStreamWithDefaultFormat_KeepsOpenXmlStreamSave() {
            using var stream = new MemoryStream();
            using (WordDocument document = WordDocument.Create()) {
                document.AddParagraph("Default stream format");
                document.Save(stream, new WordSaveOptions());
            }

            byte[] bytes = stream.ToArray();
            Assert.True(bytes.Length > 4);
            Assert.Equal((byte)'P', bytes[0]);
            Assert.Equal((byte)'K', bytes[1]);

            stream.Seek(0, SeekOrigin.Begin);
            using WordDocument reloaded = WordDocument.Load(stream);

            Assert.False(reloaded.SourceFormat == WordFileFormat.Doc);
            WordParagraph paragraph = Assert.Single(reloaded.Paragraphs, paragraph => !string.IsNullOrEmpty(paragraph.Text));
            Assert.Equal("Default stream format", paragraph.Text);
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocPropertiesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            DateTime created = new DateTime(2026, 6, 29, 10, 0, 0, DateTimeKind.Utc);
            DateTime modified = new DateTime(2026, 6, 29, 10, 30, 0, DateTimeKind.Utc);
            DateTime reviewedAt = new DateTime(2026, 6, 29, 11, 0, 0, DateTimeKind.Utc);

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Metadata native DOC");
                    document.Properties.Title = "Native DOC Metadata Title";
                    document.Properties.Subject = "Native DOC metadata subject";
                    document.Properties.Author = "OfficeIMO Native DOC";
                    document.Properties.Keywords = "doc, metadata, native";
                    document.Properties.Description = "Native DOC metadata comments";
                    document.Properties.Category = "Native Category";
                    document.Properties.Created = created;
                    document.Properties.Modified = modified;
                    document.ApplicationProperties.Company = "EvotecIT";
                    document.ApplicationProperties.Manager = "Native Manager";
                    document.CustomProperties.Set("ReleaseStatus", new OfficeCustomProperty("Ready"));
                    document.CustomProperties.Set("Reviewed", new OfficeCustomProperty(true));
                    document.CustomProperties.Set("Ticket", new OfficeCustomProperty(2004));
                    document.CustomProperties.Set("Score", new OfficeCustomProperty(98.5d));
                    document.CustomProperties.Set("ReviewedAt", new OfficeCustomProperty(reviewedAt));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Native DOC Metadata Title", reloaded.Properties.Title);
                Assert.Equal("Native DOC metadata subject", reloaded.Properties.Subject);
                Assert.Equal("OfficeIMO Native DOC", reloaded.Properties.Author);
                Assert.Equal("doc, metadata, native", reloaded.Properties.Keywords);
                Assert.Equal("Native DOC metadata comments", reloaded.Properties.Description);
                Assert.Equal("Native Category", reloaded.Properties.Category);
                AssertSameInstant(created, reloaded.Properties.Created);
                AssertSameInstant(modified, reloaded.Properties.Modified);
                Assert.Equal("EvotecIT", reloaded.ApplicationProperties.Company);
                Assert.Equal("Native Manager", reloaded.ApplicationProperties.Manager);
                Assert.Equal("Ready", reloaded.CustomProperties["ReleaseStatus"].Text);
                Assert.True(reloaded.CustomProperties["Reviewed"].Bool);
                Assert.Equal(2004, reloaded.CustomProperties["Ticket"].NumberInteger);
                Assert.Equal(98.5d, reloaded.CustomProperties["Score"].NumberDouble);
                AssertSameInstant(reviewedAt, reloaded.CustomProperties["ReviewedAt"].Date);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBoldItalicRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("plain ");
                    paragraph.AddText("bold ").Bold();
                    paragraph.AddText("italic").Italic();

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] runs = reloaded.Paragraphs.ToArray();
                Assert.Equal(3, runs.Length);
                Assert.Equal("plain ", runs[0].Text);
                Assert.False(runs[0].Bold);
                Assert.False(runs[0].Italic);
                Assert.Equal("bold ", runs[1].Text);
                Assert.True(runs[1].Bold);
                Assert.False(runs[1].Italic);
                Assert.Equal("italic", runs[2].Text);
                Assert.False(runs[2].Bold);
                Assert.True(runs[2].Italic);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocUnderlineSizeColorStrikeVerticalHighlightAndSpacingRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("plain ");
                    paragraph.AddText("under ").Underline(WordUnderlineStyle.Single);
                    paragraph.AddText("sized ").FontSize(global::OfficeIMO.OfficeLength.Points(14));
                    paragraph.AddText("strike ").Strikethrough();
                    paragraph.AddText("double ").DoubleStrikethrough();
                    paragraph.AddText("outline ").Outline();
                    paragraph.AddText("shadow ").Shadow();
                    paragraph.AddText("emboss ").Emboss();
                    WordParagraph imprint = paragraph.AddText("imprint ");
                    imprint.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Imprint = new Imprint();
                    });
                    WordParagraph hidden = paragraph.AddText("hidden ");
                    hidden.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Vanish = new Vanish();
                    });
                    WordParagraph proof = paragraph.AddText("proof ");
                    proof.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.NoProof = new NoProof();
                    });
                    paragraph.AddText("caps ").CapsStyle(WordCapsStyle.Caps);
                    paragraph.AddText("small ").SmallCaps();
                    paragraph.AddText("super ").Superscript();
                    paragraph.AddText("sub ").Subscript();
                    paragraph.AddText("mark ").Highlight(WordHighlightColor.Yellow);
                    WordParagraph spaced = paragraph.AddText("space ");
                    spaced.Spacing = OfficeLength.Emus((long)(80) * 635);
                    paragraph.AddText("color").Color(OfficeColor.Parse("336699"));

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, "plain under sized strike double outline shadow emboss imprint hidden ".Length, "proof ".Length, 0x0875, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, "plain under sized strike double outline shadow emboss imprint hidden proof caps small super sub mark ".Length, "space ".Length, 0x8840, 0x50, 0x00);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] runs = reloaded.Paragraphs.ToArray();
                Assert.Equal(18, runs.Length);
                Assert.Equal("plain ", runs[0].Text);
                Assert.Null(runs[0].Underline);
                Assert.False(runs[0].Strikethrough);
                Assert.False(runs[0].DoubleStrikethrough);
                Assert.False(runs[0].Outline);
                Assert.False(runs[0].Shadow);
                Assert.False(runs[0].Emboss);
                Assert.Null(runs[0].RunXml()?.RunProperties?.Imprint);
                Assert.Null(runs[0].RunXml()?.RunProperties?.Vanish);
                Assert.Null(runs[0].RunXml()?.RunProperties?.NoProof);
                Assert.Equal(WordCapsStyle.None, runs[0].CapsStyle);
                Assert.Null(runs[0].VerticalTextAlignment);
                Assert.Null(runs[0].Highlight);
                Assert.Equal("under ", runs[1].Text);
                Assert.Equal(WordUnderlineStyle.Single, runs[1].Underline);
                Assert.Equal("sized ", runs[2].Text);
                Assert.Equal(14, runs[2].FontSize?.ToPoints());
                Assert.Equal("strike ", runs[3].Text);
                Assert.True(runs[3].Strikethrough);
                Assert.Equal("double ", runs[4].Text);
                Assert.True(runs[4].DoubleStrikethrough);
                Assert.Equal("outline ", runs[5].Text);
                Assert.True(runs[5].Outline);
                Assert.Equal("shadow ", runs[6].Text);
                Assert.True(runs[6].Shadow);
                Assert.Equal("emboss ", runs[7].Text);
                Assert.True(runs[7].Emboss);
                Assert.Equal("imprint ", runs[8].Text);
                Assert.NotNull(runs[8].RunXml()?.RunProperties?.Imprint);
                Assert.Equal("hidden ", runs[9].Text);
                Assert.NotNull(runs[9].RunXml()?.RunProperties?.Vanish);
                Assert.Equal("proof ", runs[10].Text);
                Assert.NotNull(runs[10].RunXml()?.RunProperties?.NoProof);
                Assert.Equal("caps ", runs[11].Text);
                Assert.Equal(WordCapsStyle.Caps, runs[11].CapsStyle);
                Assert.Equal("small ", runs[12].Text);
                Assert.Equal(WordCapsStyle.SmallCaps, runs[12].CapsStyle);
                Assert.Equal("super ", runs[13].Text);
                Assert.Equal(WordVerticalTextPosition.Superscript, runs[13].VerticalTextAlignment);
                Assert.Equal("sub ", runs[14].Text);
                Assert.Equal(WordVerticalTextPosition.Subscript, runs[14].VerticalTextAlignment);
                Assert.Equal("mark ", runs[15].Text);
                Assert.Equal(WordHighlightColor.Yellow, runs[15].Highlight);
                Assert.Equal("space ", runs[16].Text);
                Assert.Equal(OfficeLength.Emus(80L * 635), runs[16].Spacing);
                Assert.Equal("color", runs[17].Text);
                Assert.Equal(OfficeColor.Parse("336699"), runs[17].Color);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFontFamilyRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("plain ");
                    paragraph.AddText("font").FontFamily("Courier New");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] runs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, runs.Length);
                Assert.Equal("plain ", runs[0].Text);
                Assert.Null(runs[0].FontFamily);
                Assert.Equal("font", runs[1].Text);
                Assert.Equal("Courier New", runs[1].FontFamily);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCapsWhenSiblingToggleIsOffAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    WordParagraph caps = paragraph.AddText("caps ");
                    caps.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Caps = new Caps();
                        r.RunProperties.SmallCaps = new SmallCaps {
                            Val = false
                        };
                    });

                    WordParagraph smallCaps = paragraph.AddText("small");
                    smallCaps.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Caps = new Caps {
                            Val = false
                        };
                        r.RunProperties.SmallCaps = new SmallCaps();
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] runs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, runs.Length);
                Assert.Equal("caps ", runs[0].Text);
                Assert.Equal(WordCapsStyle.Caps, runs[0].CapsStyle);
                Assert.Equal("small", runs[1].Text);
                Assert.Equal(WordCapsStyle.SmallCaps, runs[1].CapsStyle);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocExplicitOffRunTogglesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph formatted = document.AddParagraph("off");
                    formatted.EditRun(r => {
                        r.RunProperties = new RunProperties(
                            new Bold { Val = false },
                            new BoldComplexScript { Val = false },
                            new Italic { Val = false },
                            new ItalicComplexScript { Val = false },
                            new Strike { Val = false },
                            new DoubleStrike { Val = false },
                            new Outline { Val = false },
                            new Shadow { Val = false },
                            new Emboss { Val = false },
                            new Imprint { Val = false },
                            new Vanish { Val = false },
                            new NoProof { Val = false },
                            new Caps { Val = false },
                            new SmallCaps { Val = false });
                    });

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0835, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0836, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0837, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x2A53, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0838, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0839, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0858, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0854, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x083B, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x0875, 0);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "off".Length, 0x083A, 0);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph run = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("off", run.Text);
                RunProperties runProperties = Assert.IsType<RunProperties>(run.RunXml()?.RunProperties);
                Assert.False(Assert.IsType<Bold>(runProperties.GetFirstChild<Bold>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<BoldComplexScript>(runProperties.GetFirstChild<BoldComplexScript>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Italic>(runProperties.GetFirstChild<Italic>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<ItalicComplexScript>(runProperties.GetFirstChild<ItalicComplexScript>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Strike>(runProperties.GetFirstChild<Strike>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<DoubleStrike>(runProperties.GetFirstChild<DoubleStrike>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Outline>(runProperties.GetFirstChild<Outline>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Shadow>(runProperties.GetFirstChild<Shadow>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Emboss>(runProperties.GetFirstChild<Emboss>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Imprint>(runProperties.GetFirstChild<Imprint>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Vanish>(runProperties.GetFirstChild<Vanish>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<NoProof>(runProperties.GetFirstChild<NoProof>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<Caps>(runProperties.GetFirstChild<Caps>()).Val?.Value ?? true);
                Assert.False(Assert.IsType<SmallCaps>(runProperties.GetFirstChild<SmallCaps>()).Val?.Value ?? true);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocComplexScriptBoldItalicAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("plain ");
                    WordParagraph formatted = paragraph.AddText("formatted");
                    formatted.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.BoldComplexScript = new BoldComplexScript();
                        r.RunProperties.ItalicComplexScript = new ItalicComplexScript();
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] runs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, runs.Length);
                Assert.Equal("plain ", runs[0].Text);
                Assert.False(runs[0].Bold);
                Assert.False(runs[0].Italic);
                Assert.Equal("formatted", runs[1].Text);
                Assert.True(runs[1].Bold);
                Assert.True(runs[1].Italic);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSingleScriptFontFamilyAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph run = document.AddParagraph("Font");
                    run.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.RunFonts = new RunFonts {
                            ComplexScript = "Courier New"
                        };
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedRun = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Font", reloadedRun.Text);
                Assert.Equal("Courier New", reloadedRun.FontFamily);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocMatchingScriptFontFamiliesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph run = document.AddParagraph("Font");
                    run.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.RunFonts = new RunFonts {
                            Ascii = "Courier New",
                            HighAnsi = "Courier New",
                            EastAsia = "Courier New",
                            ComplexScript = "Courier New"
                        };
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedRun = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Font", reloadedRun.Text);
                Assert.Equal("Courier New", reloadedRun.FontFamily);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocMatchingComplexScriptFontSizeAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph run = document.AddParagraph("Sized");
                    run.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.FontSize = new FontSize { Val = "28" };
                        r.RunProperties.FontSizeComplexScript = new FontSizeComplexScript { Val = "28" };
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedRun = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Sized", reloadedRun.Text);
                Assert.Equal(14, reloadedRun.FontSize?.ToPoints());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTabsAndReloadsAsWordTabRuns() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("Left");
                    paragraph.AddTab();
                    paragraph.AddText("Right");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Paragraph reloadedParagraph = Assert.Single(WordPartXml.Body(reloaded).Elements<Paragraph>());
                Assert.Single(reloadedParagraph.Descendants<TabChar>());
                Assert.DoesNotContain(reloadedParagraph.Descendants<Text>(), text => text.Text.Contains('\t'));
                Assert.Equal(new[] { "Left", "Right" }, reloadedParagraph.Descendants<Text>().Select(text => text.Text).ToArray());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBreaksAndReloadsAsWordBreakRuns() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph();
                    paragraph.AddText("Line");
                    paragraph.AddBreak();
                    paragraph.AddText("Break");
                    paragraph.Edit(p => p.Append(new Run(new CarriageReturn())));
                    paragraph.AddText("Return");
                    paragraph.AddBreak(WordBreakType.Column);
                    paragraph.AddText("Column");
                    paragraph.AddBreak(WordBreakType.Page);
                    paragraph.AddText("Page");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Paragraph reloadedParagraph = Assert.Single(WordPartXml.Body(reloaded).Elements<Paragraph>());
                Break[] breaks = reloadedParagraph.Descendants<Break>().ToArray();
                Assert.Equal(4, breaks.Length);
                Assert.Null(breaks[0].Type);
                Assert.Null(breaks[1].Type);
                Assert.Equal(BreakValues.Column, breaks[2].Type!.Value);
                Assert.Equal(BreakValues.Page, breaks[3].Type!.Value);
                Assert.DoesNotContain(reloadedParagraph.Descendants<Text>(), text => text.Text.Contains('\v') || text.Text.Contains('\u000E') || text.Text.Contains('\f'));
                Assert.Equal(new[] { "Line", "Break", "Return", "Column", "Page" }, reloadedParagraph.Descendants<Text>().Select(text => text.Text).ToArray());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSoftAndNoBreakHyphenRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string noBreak = LegacyDocSpecialCharacters.NoBreakHyphen.ToString();
            string soft = LegacyDocSpecialCharacters.SoftHyphen.ToString();

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph body = document.AddParagraph("Body");
                    body.Edit(p => {
                        p.Append(
                            new Run(new NoBreakHyphen()),
                            new Run(new Text("NoBreak") { Space = SpaceProcessingModeValues.Preserve }),
                            new Run(new SoftHyphen()),
                            new Run(new Text("Soft") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordParagraph linked = document.AddParagraph("Link ");
                    linked.AddHyperlink("A", new Uri("https://officeimo.net/hyphens"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, linked.Hyperlink!.ElementNode, hyperlink => {
                        hyperlink.Append(new Run(new NoBreakHyphen()));
                        hyperlink.Append(new Run(new Text("B") { Space = SpaceProcessingModeValues.Preserve }));
                        hyperlink.Append(new Run(new SoftHyphen()));
                        hyperlink.Append(new Run(new Text("C") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Header");
                    header.Edit(p => p.Append(new Run(new NoBreakHyphen()), new Run(new Text("NoBreak")), new Run(new SoftHyphen()), new Run(new Text("Soft"))));
                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Footer");
                    footer.Edit(p => p.Append(new Run(new NoBreakHyphen()), new Run(new Text("NoBreak")), new Run(new SoftHyphen()), new Run(new Text("Soft"))));

                    WordParagraph paragraph = document.AddParagraph("Notes");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote").Paragraph;
                    footnoteReference.FootNote!.Paragraphs![1].Edit(p => p.Append(new Run(new NoBreakHyphen()), new Run(new Text("NoBreak")), new Run(new SoftHyphen()), new Run(new Text("Soft"))));
                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote").Paragraph;
                    endnoteReference.EndNote!.Paragraphs![1].Edit(p => p.Append(new Run(new NoBreakHyphen()), new Run(new Text("NoBreak")), new Run(new SoftHyphen()), new Run(new Text("Soft"))));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Xml().InnerText == $"Body{noBreak}NoBreak{soft}Soft");

                WordHyperlink link = Assert.Single(reloaded.Hyperlinks, item => item.Uri?.ToString() == "https://officeimo.net/hyphens");
                Assert.Equal($"A{noBreak}B{soft}C", GetHyperlinkText(ReadHyperlinkXml(link)));

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Equal($"Header{noBreak}NoBreak{soft}Soft", Assert.Single(reloadedSection.PageSetup.Header.Paragraphs).Xml().InnerText);
                Assert.Equal($"Footer{noBreak}NoBreak{soft}Soft", Assert.Single(reloadedSection.PageSetup.Footer.Paragraphs).Xml().InnerText);
                Assert.Equal($" Footnote{noBreak}NoBreak{soft}Soft", Assert.Single(reloaded.FootNotes).Paragraphs![1].Xml().InnerText);
                Assert.Equal($" Endnote{noBreak}NoBreak{soft}Soft", Assert.Single(reloaded.EndNotes).Paragraphs![1].Xml().InnerText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresLastRenderedPageBreakMarkersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph body = document.AddParagraph("Body");
                    body.Edit(p => p.Append(new Run(new LastRenderedPageBreak()), new Run(new Text("After"))));

                    WordParagraph linked = document.AddParagraph("Link ");
                    linked.AddHyperlink("A", new Uri("https://officeimo.net/rendered-page-break"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, linked.Hyperlink!.ElementNode, hyperlink => {
                        hyperlink.Append(new Run(new LastRenderedPageBreak()));
                        hyperlink.Append(new Run(new Text("B") { Space = SpaceProcessingModeValues.Preserve }));
                    });

                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Header");
                    header.Edit(p => p.Append(new Run(new LastRenderedPageBreak()), new Run(new Text("After"))));
                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Footer");
                    footer.Edit(p => p.Append(new Run(new LastRenderedPageBreak()), new Run(new Text("After"))));

                    WordParagraph paragraph = document.AddParagraph("Notes");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote").Paragraph;
                    footnoteReference.FootNote!.Paragraphs![1].Edit(p => p.Append(new Run(new LastRenderedPageBreak()), new Run(new Text("After"))));
                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote").Paragraph;
                    endnoteReference.EndNote!.Paragraphs![1].Edit(p => p.Append(new Run(new LastRenderedPageBreak()), new Run(new Text("After"))));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Xml().InnerText == "BodyAfter");
                Assert.DoesNotContain(reloaded.Paragraphs, paragraph => paragraph.Xml().Descendants<LastRenderedPageBreak>().Any());

                WordHyperlink link = Assert.Single(reloaded.Hyperlinks, item => item.Uri?.ToString() == "https://officeimo.net/rendered-page-break");
                Assert.Equal("AB", GetHyperlinkText(ReadHyperlinkXml(link)));
                Assert.False(ReadHyperlinkXml(link).Descendants<LastRenderedPageBreak>().Any());

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.Equal("HeaderAfter", Assert.Single(reloadedSection.PageSetup.Header.Paragraphs).Xml().InnerText);
                Assert.Equal("FooterAfter", Assert.Single(reloadedSection.PageSetup.Footer.Paragraphs).Xml().InnerText);
                Assert.Equal(" FootnoteAfter", Assert.Single(reloaded.FootNotes).Paragraphs![1].Xml().InnerText);
                Assert.Equal(" EndnoteAfter", Assert.Single(reloaded.EndNotes).Paragraphs![1].Xml().InnerText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresProofErrorMarkersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph body = document.AddParagraph("Body");
                    body.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.SpellStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.SpellEnd }));
                    WordParagraph bodyLink = document.AddParagraph("BodyLink ");
                    bodyLink.AddHyperlink("site", new Uri("https://officeimo.net/proofing"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, bodyLink.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph cell = table.Rows[0].Cells[0].AddParagraph("Cell", removeExistingParagraphs: true);
                    cell.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.GrammarStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.GrammarEnd }));
                    cell.AddHyperlink("link", new Uri("https://officeimo.net/table-proofing"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, cell.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));

                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Header");
                    header.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.SpellStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.SpellEnd }));
                    header.AddHyperlink("link", new Uri("https://officeimo.net/header-proofing"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, header.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));
                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Footer");
                    footer.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.SpellStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.SpellEnd }));
                    footer.AddHyperlink("link", new Uri("https://officeimo.net/footer-proofing"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footer.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));

                    WordParagraph paragraph = document.AddParagraph("Notes");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs![1];
                    footnoteBody.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.SpellStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.SpellEnd }));
                    footnoteBody.AddHyperlink("link", new Uri("https://officeimo.net/footnote-proofing"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, footnoteBody.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));
                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote").Paragraph;
                    WordParagraph endnoteBody = endnoteReference.EndNote!.Paragraphs![1];
                    endnoteBody.Edit(p => p.Append(new ProofError { Type = ProofingErrorValues.SpellStart }, new Run(new Text("After")), new ProofError { Type = ProofingErrorValues.SpellEnd }));
                    endnoteBody.AddHyperlink("link", new Uri("mailto:endnote-proofing@example.org"), new WordHyperlinkOptions { ApplyStyle = true });
                    WordNodeXml.Edit<Hyperlink>(document, endnoteBody.Hyperlink!.ElementNode, h => AddProofErrorBoundary(h));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Xml().InnerText == "BodyAfter");
                WordHyperlink bodyHyperlink = Assert.Single(DistinctHyperlinks(reloaded.Hyperlinks), link => link.Uri?.ToString() == "https://officeimo.net/proofing");
                Assert.Equal("site", bodyHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(bodyHyperlink).Descendants<ProofError>());
                Assert.DoesNotContain(reloaded.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph reloadedCell = reloadedTable.Rows[0].Cells[0].Paragraphs
                    .First(paragraph => paragraph.Xml().InnerText == "CellAfterlink");
                Assert.Equal("CellAfterlink", reloadedCell.Xml().InnerText);
                Assert.DoesNotContain(reloadedTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                WordHyperlink tableHyperlink = Assert.Single(
                    DistinctHyperlinks(reloadedTable.Rows[0].Cells[0].Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => link?.Uri?.ToString() == "https://officeimo.net/table-proofing")!;
                Assert.Equal("link", tableHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(tableHyperlink).Descendants<ProofError>());

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                WordParagraph reloadedHeader = reloadedSection.PageSetup.Header.Paragraphs
                    .First(paragraph => paragraph.Xml().InnerText == "HeaderAfterlink");
                Assert.Equal("HeaderAfterlink", reloadedHeader.Xml().InnerText);
                Assert.DoesNotContain(reloadedSection.PageSetup.Header.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                WordHyperlink headerHyperlink = Assert.Single(
                    DistinctHyperlinks(reloadedSection.PageSetup.Header.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => link?.Uri?.ToString() == "https://officeimo.net/header-proofing")!;
                Assert.Equal("link", headerHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(headerHyperlink).Descendants<ProofError>());
                WordParagraph reloadedFooter = reloadedSection.PageSetup.Footer.Paragraphs
                    .First(paragraph => paragraph.Xml().InnerText == "FooterAfterlink");
                Assert.Equal("FooterAfterlink", reloadedFooter.Xml().InnerText);
                Assert.DoesNotContain(reloadedSection.PageSetup.Footer.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                WordHyperlink footerHyperlink = Assert.Single(
                    DistinctHyperlinks(reloadedSection.PageSetup.Footer.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()).Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => link?.Uri?.ToString() == "https://officeimo.net/footer-proofing")!;
                Assert.Equal("link", footerHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(footerHyperlink).Descendants<ProofError>());
                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                Assert.Equal(" FootnoteAfterlink", footnote.Paragraphs![1].Xml().InnerText);
                WordHyperlink footnoteHyperlink = Assert.Single(
                    DistinctHyperlinks(footnote.Paragraphs![1].GetRuns().Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => link?.Uri?.ToString() == "https://officeimo.net/footnote-proofing")!;
                Assert.Equal("link", footnoteHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(footnoteHyperlink).Descendants<ProofError>());
                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                Assert.Equal(" EndnoteAfterlink", endnote.Paragraphs![1].Xml().InnerText);
                WordHyperlink endnoteHyperlink = Assert.Single(
                    DistinctHyperlinks(endnote.Paragraphs![1].GetRuns().Where(run => run.IsHyperlink).Select(run => run.Hyperlink)),
                    link => link?.Uri?.ToString() == "mailto:endnote-proofing@example.org")!;
                Assert.Equal("link", endnoteHyperlink.Text);
                Assert.Empty(ReadHyperlinkXml(endnoteHyperlink).Descendants<ProofError>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresProofErrorMarkersInsideComplexPageFields() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph body = document.AddParagraph("Body field ");
                    body.AddField(WordFieldType.Page, advanced: true);
                    body.Edit(AddProofErrorAroundComplexFieldResults);

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph cell = table.Rows[0].Cells[0].AddParagraph("Cell field ", removeExistingParagraphs: true);
                    cell.AddField(WordFieldType.Page, advanced: true);
                    cell.Edit(AddProofErrorAroundComplexFieldResults);

                    WordSection section = document.Sections[0];
                    WordParagraph header = section.PageSetup.Header.AddParagraph("Header field ");
                    header.AddField(WordFieldType.Page, advanced: true);
                    header.Edit(AddProofErrorAroundComplexFieldResults);

                    WordParagraph footer = section.PageSetup.Footer.AddParagraph("Footer field ");
                    footer.AddField(WordFieldType.Page, advanced: true);
                    footer.Edit(AddProofErrorAroundComplexFieldResults);

                    WordParagraph paragraph = document.AddParagraph("Notes");
                    WordParagraph footnoteBody = paragraph.AddFootNote("Footnote").Paragraph.FootNote!.Paragraphs![1];
                    footnoteBody.AddField(WordFieldType.Page, advanced: true);
                    footnoteBody.Edit(AddProofErrorAroundComplexFieldResults);

                    WordParagraph endnoteBody = paragraph.AddEndNote("Endnote").Paragraph.EndNote!.Paragraphs![1];
                    endnoteBody.AddField(WordFieldType.Page, advanced: true);
                    endnoteBody.Edit(AddProofErrorAroundComplexFieldResults);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.DoesNotContain(reloaded.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(reloaded.Paragraphs, paragraph => paragraph.Text == "Body field " && HasCachedPageField(paragraph));

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.DoesNotContain(reloadedTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(reloadedTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Text == "Cell field " && HasCachedPageField(paragraph));

                WordSection reloadedSection = Assert.Single(reloaded.Sections);
                Assert.DoesNotContain(reloadedSection.PageSetup.Header.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(reloadedSection.PageSetup.Header.Paragraphs, paragraph => paragraph.Text == "Header field " && HasCachedPageField(paragraph));
                Assert.DoesNotContain(reloadedSection.PageSetup.Footer.Paragraphs, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(reloadedSection.PageSetup.Footer.Paragraphs, paragraph => paragraph.Text == "Footer field " && HasCachedPageField(paragraph));

                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                Assert.DoesNotContain(footnote.Paragraphs!, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(footnote.Paragraphs!, paragraph => paragraph.Text == " Footnote" && HasCachedPageField(paragraph));

                WordEndNote endnote = Assert.Single(reloaded.EndNotes);
                Assert.DoesNotContain(endnote.Paragraphs!, paragraph => paragraph.Xml().Descendants<ProofError>().Any());
                Assert.Contains(endnote.Paragraphs!, paragraph => paragraph.Text == " Endnote" && HasCachedPageField(paragraph));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("left");
                    document.AddParagraph("center").Alignment = WordParagraphAlignment.Center;
                    document.AddParagraph("right").Alignment = WordParagraphAlignment.Right;

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(3, paragraphs.Length);
                Assert.Equal("left", paragraphs[0].Text);
                Assert.Null(paragraphs[0].Alignment);
                Assert.Equal("center", paragraphs[1].Text);
                Assert.Equal(WordParagraphAlignment.Center, paragraphs[1].Alignment);
                Assert.Equal("right", paragraphs[2].Text);
                Assert.Equal(WordParagraphAlignment.Right, paragraphs[2].Alignment);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphSpacingAndIndentationAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("plain");
                    WordParagraph formatted = document.AddParagraph("formatted");
                    formatted.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
                    formatted.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
                    formatted.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple(1.5);
                    formatted.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
                    formatted.IndentationAfter = global::OfficeIMO.OfficeLength.Points(18D);
                    formatted.IndentationFirstLine = global::OfficeIMO.OfficeLength.Points(12D);
                    WordParagraph hanging = document.AddParagraph("hanging");
                    hanging.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
                    hanging.IndentationHanging = global::OfficeIMO.OfficeLength.Points(18D);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(3, paragraphs.Length);
                Assert.Equal("plain", paragraphs[0].Text);
                Assert.Null(checked((int?)(paragraphs[0].LineSpacingBefore?.ToTwips())));
                Assert.Null(checked((int?)(paragraphs[0].IndentationBefore?.ToTwips())));
                Assert.Equal("formatted", paragraphs[1].Text);
                Assert.Equal(240, checked((int?)(paragraphs[1].LineSpacingBefore?.ToTwips())));
                Assert.Equal(120, checked((int?)(paragraphs[1].LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, paragraphs[1].NativeLineSpacingValue);
                Assert.Equal(720, checked((int?)(paragraphs[1].IndentationBefore?.ToTwips())));
                Assert.Equal(360, checked((int?)(paragraphs[1].IndentationAfter?.ToTwips())));
                Assert.Equal(240, checked((int?)(paragraphs[1].IndentationFirstLine?.ToTwips())));
                Assert.Equal("hanging", paragraphs[2].Text);
                Assert.Equal(720, checked((int?)(paragraphs[2].IndentationBefore?.ToTwips())));
                Assert.Equal(360, checked((int?)(paragraphs[2].IndentationHanging?.ToTwips())));
                Assert.Null(checked((int?)(paragraphs[2].IndentationFirstLine?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphTabStopsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("plain");
                    WordParagraph paragraph = document.AddParagraph("tabs");
                    paragraph.AddTabStop(OfficeLength.Points(72), WordTabAlignment.Left, WordTabLeader.None);
                    paragraph.AddTabStop(OfficeLength.Points(144), WordTabAlignment.Decimal, WordTabLeader.Dot);
                    paragraph.AddTabStop(OfficeLength.Points(216), WordTabAlignment.Right, WordTabLeader.Underscore);
                    WordParagraph clear = document.AddParagraph("clear");
                    clear.AddTabStop(OfficeLength.Points(72), WordTabAlignment.Clear, WordTabLeader.None);
                    clear.AddTabStop(OfficeLength.Points(108), WordTabAlignment.Bar, WordTabLeader.None);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(3, paragraphs.Length);
                Assert.Equal("plain", paragraphs[0].Text);
                Assert.Empty(paragraphs[0].TabStops);
                Assert.Equal("tabs", paragraphs[1].Text);
                Assert.Equal(3, paragraphs[1].TabStops.Count);
                Assert.Equal(OfficeLength.Points(72), paragraphs[1].TabStops[0].Position);
                Assert.Equal(WordTabAlignment.Left, paragraphs[1].TabStops[0].Alignment);
                Assert.Equal(WordTabLeader.None, paragraphs[1].TabStops[0].Leader);
                Assert.Equal(OfficeLength.Points(144), paragraphs[1].TabStops[1].Position);
                Assert.Equal(WordTabAlignment.Decimal, paragraphs[1].TabStops[1].Alignment);
                Assert.Equal(WordTabLeader.Dot, paragraphs[1].TabStops[1].Leader);
                Assert.Equal(OfficeLength.Points(216), paragraphs[1].TabStops[2].Position);
                Assert.Equal(WordTabAlignment.Right, paragraphs[1].TabStops[2].Alignment);
                Assert.Equal(WordTabLeader.Underscore, paragraphs[1].TabStops[2].Leader);
                Assert.Equal("clear", paragraphs[2].Text);
                Assert.Equal(2, paragraphs[2].TabStops.Count);
                Assert.Equal(OfficeLength.Points(72), paragraphs[2].TabStops[0].Position);
                Assert.Equal(WordTabAlignment.Clear, paragraphs[2].TabStops[0].Alignment);
                Assert.Equal(OfficeLength.Points(108), paragraphs[2].TabStops[1].Position);
                Assert.Equal(WordTabAlignment.Bar, paragraphs[2].TabStops[1].Alignment);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSimpleNumberedListAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordList list = document.AddList(WordListStyle.Numbered);
                    list.AddItem("numbered one");
                    list.AddItem("numbered nested", level: 1);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x0A, 0x26, 0x00, 0x0B, 0x46, 0x01, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmPIlvl and sprmPIlfo for the first list item.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x0A, 0x26, 0x01, 0x0B, 0x46, 0x01, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmPIlvl and sprmPIlfo for the nested list item.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, paragraphs.Length);
                Assert.Equal("numbered one", paragraphs[0].Text);
                Assert.True(paragraphs[0].IsListItem);
                Assert.Equal(0, paragraphs[0].ListItemLevel);
                Assert.Equal("numbered nested", paragraphs[1].Text);
                Assert.True(paragraphs[1].IsListItem);
                Assert.Equal(1, paragraphs[1].ListItemLevel);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphVerticalCharacterAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("vertical alignment");
                    paragraph.VerticalCharacterAlignmentOnLine = WordVerticalCharacterAlignment.Center;

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x39, 0x44, 0x01, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmPWAlignFont for centered vertical character alignment.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("vertical alignment", reloadedParagraph.Text);
                Assert.Equal(WordVerticalCharacterAlignment.Center, reloadedParagraph.VerticalCharacterAlignmentOnLine);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphOutlineLevelAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("outline level");
                    paragraph.Edit(p => {
                        ParagraphProperties properties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        properties.OutlineLevel = new OutlineLevel { Val = 2 };
                    });

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x40, 0x26, 0x02),
                    "Expected the native DOC paragraph property stream to contain sprmPOutLvl for paragraph outline level 2.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("outline level", reloadedParagraph.Text);
                Assert.Equal(2, reloadedParagraph.Xml().ParagraphProperties?.OutlineLevel?.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphSuppressLineNumbersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("suppress line numbers");
                    paragraph.Edit(p => p.ParagraphProperties!.Append(new SuppressLineNumbers()));

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x0C, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFNoLineNumb for suppressing paragraph line numbers.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("suppress line numbers", reloadedParagraph.Text);
                Assert.NotNull(reloadedParagraph.Xml().ParagraphProperties?.GetFirstChild<SuppressLineNumbers>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphSuppressAutoHyphensAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("suppress auto hyphens");
                    paragraph.Edit(p => p.ParagraphProperties!.Append(new SuppressAutoHyphens()));

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x2A, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFNoAutoHyph for suppressing automatic paragraph hyphenation.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("suppress auto hyphens", reloadedParagraph.Text);
                Assert.NotNull(reloadedParagraph.Xml().ParagraphProperties?.GetFirstChild<SuppressAutoHyphens>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphContextualSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("contextual spacing");
                    paragraph.Edit(p => p.ParagraphProperties!.Append(new ContextualSpacing()));

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x6D, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFContextualSpacing for contextual paragraph spacing.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("contextual spacing", reloadedParagraph.Text);
                Assert.NotNull(reloadedParagraph.Xml().ParagraphProperties?.GetFirstChild<ContextualSpacing>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphMirrorIndentsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("mirror indents");
                    paragraph.Edit(p => p.ParagraphProperties!.Append(new MirrorIndents()));

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x70, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFMirrorIndents for mirrored paragraph indents.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("mirror indents", reloadedParagraph.Text);
                Assert.NotNull(reloadedParagraph.Xml().ParagraphProperties?.GetFirstChild<MirrorIndents>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Theory]
        [MemberData(nameof(LegacyDocParagraphTypographyPropertyCases))]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphTypographyPropertiesAndReloadsThroughLegacyReader(string _, string text, ushort sprm, Type propertyType) {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph(text);
                    paragraph.Edit(p => p.ParagraphProperties!.Append(CreateParagraphProperty(propertyType)));

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, (byte)(sprm & 0xFF), (byte)(sprm >> 8), 0x01),
                    $"Expected the native DOC paragraph property stream to contain 0x{sprm:X4} for {propertyType.Name}.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal(text, reloadedParagraph.Text);
                AssertParagraphProperty(reloadedParagraph.Xml().ParagraphProperties, propertyType);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphBiDiAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("bidirectional paragraph");
                    paragraph.BiDi = true;

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x41, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFBiDi for right-to-left paragraph layout.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("bidirectional paragraph", reloadedParagraph.Text);
                Assert.True(reloadedParagraph.BiDi);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphPaginationFlagsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("plain");
                    WordParagraph formatted = document.AddParagraph("pagination");
                    formatted.KeepLinesTogether = true;
                    formatted.KeepWithNext = true;
                    formatted.PageBreakBefore = true;
                    formatted.AvoidWidowAndOrphan = true;

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, paragraphs.Length);
                Assert.Equal("plain", paragraphs[0].Text);
                Assert.False(paragraphs[0].KeepLinesTogether);
                Assert.False(paragraphs[0].KeepWithNext);
                Assert.False(paragraphs[0].PageBreakBefore);
                Assert.False(paragraphs[0].AvoidWidowAndOrphan);
                Assert.Equal("pagination", paragraphs[1].Text);
                Assert.True(paragraphs[1].KeepLinesTogether);
                Assert.True(paragraphs[1].KeepWithNext);
                Assert.True(paragraphs[1].PageBreakBefore);
                Assert.True(paragraphs[1].AvoidWidowAndOrphan);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphShadingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("plain");
                    WordParagraph shaded = document.AddParagraph("shaded");
                    shaded.ShadingFillColor = OfficeColor.Parse("FF0000");

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x2D, 0x44, 0xC0, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmPShd80.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, paragraphs.Length);
                Assert.Equal("plain", paragraphs[0].Text);
                Assert.Null(paragraphs[0].ShadingFillColor);
                Assert.Equal("shaded", paragraphs[1].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), paragraphs[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocParagraphBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("plain");
                    WordParagraph bordered = document.AddParagraph("bordered");
                    bordered.Borders.TopStyle = WordBorderStyle.Single;
                    bordered.Borders.TopColor = OfficeColor.Parse("FF0000");
                    bordered.Borders.TopSize = OfficeLength.Points(0.5);
                    bordered.Borders.TopSpace = OfficeLength.Points(2);
                    bordered.Borders.LeftStyle = WordBorderStyle.Double;
                    bordered.Borders.LeftColor = OfficeColor.Parse("0000FF");
                    bordered.Borders.LeftSize = OfficeLength.Points(1);
                    bordered.Borders.BottomStyle = WordBorderStyle.Dotted;
                    bordered.Borders.BottomColor = OfficeColor.Parse("000000");
                    bordered.Borders.BottomSize = OfficeLength.Points(0.625);
                    bordered.Borders.RightStyle = WordBorderStyle.Dashed;
                    bordered.Borders.RightColor = OfficeColor.Parse("00FF00");
                    bordered.Borders.RightSize = OfficeLength.Points(0.75);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x24, 0x64, 0x04, 0x01, 0x06, 0x02),
                    "Expected the native DOC paragraph property stream to contain a red single top paragraph border.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x25, 0x64, 0x08, 0x03, 0x02, 0x00),
                    "Expected the native DOC paragraph property stream to contain a blue double left paragraph border.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph[] paragraphs = reloaded.Paragraphs.ToArray();
                Assert.Equal(2, paragraphs.Length);
                Assert.Equal("plain", paragraphs[0].Text);
                Assert.Null(paragraphs[0].Borders.TopStyle);
                Assert.Equal("bordered", paragraphs[1].Text);
                Assert.Equal(WordBorderStyle.Single, paragraphs[1].Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), paragraphs[1].Borders.TopColor);
                Assert.Equal(OfficeLength.Points(0.5), paragraphs[1].Borders.TopSize);
                Assert.Equal(OfficeLength.Points(2), paragraphs[1].Borders.TopSpace);
                Assert.Equal(WordBorderStyle.Double, paragraphs[1].Borders.LeftStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), paragraphs[1].Borders.LeftColor);
                Assert.Equal(OfficeLength.Points(1), paragraphs[1].Borders.LeftSize);
                Assert.Equal(WordBorderStyle.Dotted, paragraphs[1].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("000000"), paragraphs[1].Borders.BottomColor);
                Assert.Equal(OfficeLength.Points(0.625), paragraphs[1].Borders.BottomSize);
                Assert.Equal(WordBorderStyle.Dashed, paragraphs[1].Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("00FF00"), paragraphs[1].Borders.RightColor);
                Assert.Equal(OfficeLength.Points(0.75), paragraphs[1].Borders.RightSize);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnacceptedApproximateParagraphBorderColorBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Custom");
                paragraph.Borders.TopStyle = WordBorderStyle.Single;
                paragraph.Borders.TopColor = OfficeColor.Parse("336699");

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains(exception.Report.Diagnostics, finding =>
                    finding.Code == "word-doc-color-approximated" && finding.LossKind == OfficeConversionLossKind.Approximation);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocCustomStyle";
            const string projectedStyleId = "LegacyDocNativeDOCCustomStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Custom Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { Before = "120", After = "240" },
                        new ParagraphBorders(new TopBorder {
                            Val = BorderValues.Single,
                            Color = "FF0000",
                            Size = 4U,
                            Space = 2U
                        })));
                    style.Append(new StyleRunProperties(
                        new Bold(),
                        new Color { Val = "FF0000" },
                        new FontSize { Val = "28" },
                        new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" },
                        new NoProof()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled custom paragraph").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled custom paragraph", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                Assert.Equal("Native DOC Custom Style", customStyle.StyleName!.Val!.Value);
                BasedOn basedOn = Assert.IsType<BasedOn>(customStyle.GetFirstChild<BasedOn>());
                Assert.Equal(WordParagraphStyles.Normal.ToStringStyle(), basedOn.Val!.Value);

                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.Equal(JustificationValues.Center, paragraphProperties.GetFirstChild<Justification>()!.Val!.Value);
                SpacingBetweenLines spacing = Assert.IsType<SpacingBetweenLines>(paragraphProperties.GetFirstChild<SpacingBetweenLines>());
                Assert.Equal("120", spacing.Before!.Value);
                Assert.Equal("240", spacing.After!.Value);
                ParagraphBorders paragraphBorders = Assert.IsType<ParagraphBorders>(paragraphProperties.GetFirstChild<ParagraphBorders>());
                Assert.Equal(BorderValues.Single, paragraphBorders.TopBorder!.Val!.Value);
                Assert.Equal("FF0000", paragraphBorders.TopBorder.Color!.Value);
                Assert.Equal(4U, paragraphBorders.TopBorder.Size!.Value);
                Assert.Equal(2U, paragraphBorders.TopBorder.Space!.Value);

                StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(customStyle.StyleRunProperties);
                Assert.NotNull(runProperties.GetFirstChild<Bold>());
                Assert.Equal("FF0000", runProperties.GetFirstChild<Color>()!.Val!.Value);
                Assert.Equal("28", runProperties.GetFirstChild<FontSize>()!.Val!.Value);
                RunFonts runFonts = Assert.IsType<RunFonts>(runProperties.GetFirstChild<RunFonts>());
                Assert.Equal("Courier New", runFonts.Ascii!.Value);
                Assert.Equal("Courier New", runFonts.HighAnsi!.Value);
                Assert.NotNull(runProperties.GetFirstChild<NoProof>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleUnderlineAndCharacterSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnderlineSpacingStyle";
            const string projectedStyleId = "LegacyDocNativeDOCUnderlineSpacingStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Underline Spacing Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleRunProperties(
                        new Spacing { Val = 80 },
                        new Underline { Val = UnderlineValues.Single }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled underline spacing").StyleId(styleId);

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x3E, 0x2A, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmCKul for custom paragraph style underline.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x40, 0x88, 0x50, 0x00),
                    "Expected the native DOC stylesheet stream to contain sprmCDxaSpace for custom paragraph style character spacing.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled underline spacing", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(customStyle.StyleRunProperties);
                Assert.Equal(UnderlineValues.Single, runProperties.GetFirstChild<Underline>()!.Val!.Value);
                Assert.Equal(80, runProperties.GetFirstChild<Spacing>()!.Val!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleLanguageAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocLanguageStyle";
            const string projectedStyleId = "LegacyDocNativeDOCLanguageStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Language Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleRunProperties(
                        new RunFonts { Ascii = "Arial", HighAnsi = "Arial", EastAsia = "Arial", ComplexScript = "Arial" },
                        new Spacing { Val = 40 },
                        new FontSize { Val = "26" },
                        new FontSizeComplexScript { Val = "26" },
                        new Languages { Val = "pl-PL", EastAsia = "ja-JP" }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled language paragraph").StyleId(styleId);

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x6D, 0x48, 0x15, 0x04),
                    "Expected the native DOC stylesheet stream to contain sprmCRgLid0 for custom paragraph style language.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x6E, 0x48, 0x11, 0x04),
                    "Expected the native DOC stylesheet stream to contain sprmCRgLid1 for custom paragraph style East Asian language.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled language paragraph", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(customStyle.StyleRunProperties);
                Languages languages = Assert.IsType<Languages>(runProperties.GetFirstChild<Languages>());
                Assert.Equal("pl-PL", languages.Val?.Value);
                Assert.Equal("ja-JP", languages.EastAsia?.Value);
                RunFonts fonts = Assert.IsType<RunFonts>(runProperties.GetFirstChild<RunFonts>());
                Assert.Equal("Arial", fonts.Ascii?.Value);
                Assert.Equal("Arial", fonts.HighAnsi?.Value);
                Assert.Equal("Arial", fonts.EastAsia?.Value);
                Assert.Equal("Arial", fonts.ComplexScript?.Value);
                Assert.Equal(40, runProperties.GetFirstChild<Spacing>()?.Val?.Value);
                Assert.Equal("26", runProperties.GetFirstChild<FontSize>()?.Val?.Value);
                Assert.Equal("26", runProperties.GetFirstChild<FontSizeComplexScript>()?.Val?.Value);

                using var saved = new MemoryStream(reloaded.ToBytes(WordFileFormat.Docx), writable: false);
                using WordprocessingDocument reopened = WordprocessingDocument.Open(saved, isEditable: false);
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(reopened));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleCapsAndVerticalPositionAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordPartXml.EditStyles(document, styles => {
                        AddCustomParagraphStyle(styles, "NativeDocCapsStyle", "Native DOC Caps Style", new StyleRunProperties(new Caps()));
                        AddCustomParagraphStyle(styles, "NativeDocSmallCapsStyle", "Native DOC Small Caps Style", new StyleRunProperties(new SmallCaps()));
                        AddCustomParagraphStyle(styles, "NativeDocSuperStyle", "Native DOC Super Style", new StyleRunProperties(new VerticalTextAlignment { Val = VerticalPositionValues.Superscript }));
                        AddCustomParagraphStyle(styles, "NativeDocSubStyle", "Native DOC Sub Style", new StyleRunProperties(new VerticalTextAlignment { Val = VerticalPositionValues.Subscript }));
                    });
                    document.AddParagraph("Styled caps paragraph").StyleId("NativeDocCapsStyle");
                    document.AddParagraph("Styled small caps paragraph").StyleId("NativeDocSmallCapsStyle");
                    document.AddParagraph("Styled superscript paragraph").StyleId("NativeDocSuperStyle");
                    document.AddParagraph("Styled subscript paragraph").StyleId("NativeDocSubStyle");

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x3B, 0x08, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmCFCaps for custom paragraph style all-caps.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x3A, 0x08, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmCFSmallCaps for custom paragraph style small-caps.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x48, 0x2A, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmCIss superscript for custom paragraph style vertical position.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x48, 0x2A, 0x02),
                    "Expected the native DOC stylesheet stream to contain sprmCIss subscript for custom paragraph style vertical position.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(
                    new[] {
                        "Styled caps paragraph",
                        "Styled small caps paragraph",
                        "Styled superscript paragraph",
                        "Styled subscript paragraph"
                    },
                    reloaded.Paragraphs.Select(paragraph => paragraph.Text).ToArray());

                Styles reloadedStyles = WordPartXml.Styles(reloaded);
                StyleRunProperties capsProperties = AssertCustomStyleRunProperties(reloadedStyles, "LegacyDocNativeDOCCapsStyle");
                Assert.NotNull(capsProperties.GetFirstChild<Caps>());
                StyleRunProperties smallCapsProperties = AssertCustomStyleRunProperties(reloadedStyles, "LegacyDocNativeDOCSmallCapsStyle");
                Assert.NotNull(smallCapsProperties.GetFirstChild<SmallCaps>());
                StyleRunProperties superProperties = AssertCustomStyleRunProperties(reloadedStyles, "LegacyDocNativeDOCSuperStyle");
                VerticalTextAlignment superPosition = Assert.IsType<VerticalTextAlignment>(superProperties.GetFirstChild<VerticalTextAlignment>());
                Assert.Equal(VerticalPositionValues.Superscript, superPosition.Val!.Value);
                StyleRunProperties subProperties = AssertCustomStyleRunProperties(reloadedStyles, "LegacyDocNativeDOCSubStyle");
                VerticalTextAlignment subPosition = Assert.IsType<VerticalTextAlignment>(subProperties.GetFirstChild<VerticalTextAlignment>());
                Assert.Equal(VerticalPositionValues.Subscript, subPosition.Val!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedCustomParagraphStyleBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnsupportedCustomStyle";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unsupported Custom Style" });
                style.Append(new StyleParagraphProperties(new ParagraphMarkRunProperties(new Bold())));
                WordPartXml.EditStyles(document, styles => styles.Append(style));
                document.AddParagraph("Unsupported custom style").StyleId(styleId);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("unsupported paragraph property", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleSuppressLineNumbersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocSuppressLineNumbersStyle";
            const string projectedStyleId = "LegacyDocNativeDOCSuppressLineNumbersStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Suppress Line Numbers Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new SuppressLineNumbers()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled suppress line numbers").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled suppress line numbers", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<SuppressLineNumbers>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleSuppressAutoHyphensAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocSuppressAutoHyphensStyle";
            const string projectedStyleId = "LegacyDocNativeDOCSuppressAutoHyphensStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Suppress Auto Hyphens Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new SuppressAutoHyphens()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled suppress auto hyphens").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled suppress auto hyphens", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<SuppressAutoHyphens>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleContextualSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocContextualSpacingStyle";
            const string projectedStyleId = "LegacyDocNativeDOCContextualSpacingStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Contextual Spacing Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new ContextualSpacing()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled contextual spacing").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled contextual spacing", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<ContextualSpacing>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleMirrorIndentsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocMirrorIndentsStyle";
            const string projectedStyleId = "LegacyDocNativeDOCMirrorIndentsStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Mirror Indents Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new MirrorIndents()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled mirror indents").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled mirror indents", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<MirrorIndents>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStylePaginationFlagsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocPaginationStyle";
            const string projectedStyleId = "LegacyDocNativeDOCPaginationStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Pagination Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(
                        new KeepLines(),
                        new KeepNext(),
                        new PageBreakBefore(),
                        new WidowControl()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled pagination flags").StyleId(styleId);

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x05, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFKeep for style-level keep-lines.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x06, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFKeepFollow for style-level keep-next.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x07, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFPageBreakBefore for style-level page-break-before.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x31, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFWidowControl for style-level widow control.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled pagination flags", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<KeepLines>());
                Assert.NotNull(paragraphProperties.GetFirstChild<KeepNext>());
                Assert.NotNull(paragraphProperties.GetFirstChild<PageBreakBefore>());
                Assert.NotNull(paragraphProperties.GetFirstChild<WidowControl>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Theory]
        [MemberData(nameof(LegacyDocParagraphTypographyPropertyCases))]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleTypographyPropertiesAndReloadsThroughLegacyReader(string label, string text, ushort _, Type propertyType) {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string styleSuffix = propertyType.Name;
            string styleId = "NativeDoc" + styleSuffix + "Style";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC " + label + " Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(CreateParagraphProperty(propertyType)));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled " + text).StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled " + text, paragraph.Text);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(
                    styles.Elements<Style>(),
                    styleDefinition => styleDefinition.StyleId == paragraph.StyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                AssertParagraphProperty(paragraphProperties, propertyType);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleTextAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocTextAlignmentStyle";
            const string projectedStyleId = "LegacyDocNativeDOCTextAlignmentStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Text Alignment Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new TextAlignment { Val = VerticalTextAlignmentValues.Bottom }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled text alignment").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled text alignment", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                TextAlignment textAlignment = Assert.IsType<TextAlignment>(paragraphProperties.GetFirstChild<TextAlignment>());
                Assert.Equal(VerticalTextAlignmentValues.Bottom, textAlignment.Val!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleOutlineLevelAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocOutlineLevelStyle";
            const string projectedStyleId = "LegacyDocNativeDOCOutlineLevelStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Outline Level Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new OutlineLevel { Val = 3 }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled outline level").StyleId(styleId);

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x40, 0x26, 0x03),
                    "Expected the native DOC stylesheet stream to contain sprmPOutLvl for custom paragraph style outline level 3.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled outline level", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                OutlineLevel outlineLevel = Assert.IsType<OutlineLevel>(paragraphProperties.GetFirstChild<OutlineLevel>());
                Assert.Equal(3, outlineLevel.Val!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomParagraphStyleBiDiAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocBiDiStyle";
            const string projectedStyleId = "LegacyDocNativeDOCBiDiStyle";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC BiDi Style" });
                    style.Append(new BasedOn { Val = WordParagraphStyles.Normal.ToStringStyle() });
                    style.Append(new StyleParagraphProperties(new BiDi()));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));
                    document.AddParagraph("Styled bidirectional paragraph").StyleId(styleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled bidirectional paragraph", paragraph.Text);
                Assert.Equal(projectedStyleId, paragraph.StyleId);

                Styles styles = WordPartXml.Styles(reloaded);
                Style customStyle = Assert.Single(styles.Elements<Style>(), styleDefinition => styleDefinition.StyleId == projectedStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(customStyle.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<BiDi>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBuiltInStyleFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordPartXml.EditStyles(document, styles => {
                        Style headingStyle = styles.Elements<Style>().FirstOrDefault(style => style.StyleId == headingStyleId)
                            ?? new Style { Type = StyleValues.Paragraph, StyleId = headingStyleId };
                        if (headingStyle.Parent == null) {
                            styles.Append(headingStyle);
                        }

                        headingStyle.StyleParagraphProperties = new StyleParagraphProperties(
                            new Justification { Val = JustificationValues.Center },
                            new SpacingBetweenLines { Before = "120", After = "240" },
                            new TextAlignment { Val = VerticalTextAlignmentValues.Bottom });
                        headingStyle.StyleRunProperties = new StyleRunProperties(
                            new Bold(),
                            new Underline { Val = UnderlineValues.Single },
                            new Color { Val = "336699" },
                            new FontSize { Val = "32" },
                            new RunFonts { Ascii = "Courier New", HighAnsi = "Courier New" },
                            new NoProof());
                    });

                    document.AddParagraph("Styled built-in paragraph").Style(WordParagraphStyles.Heading1);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled built-in paragraph", paragraph.Text);
                Assert.Equal(headingStyleId, paragraph.StyleId);

                Styles stylesAfterReload = WordPartXml.Styles(reloaded);
                Style headingStyleAfterReload = Assert.Single(stylesAfterReload.Elements<Style>(), style => style.StyleId == headingStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(headingStyleAfterReload.StyleParagraphProperties);
                Assert.Equal(JustificationValues.Center, paragraphProperties.GetFirstChild<Justification>()!.Val!.Value);
                SpacingBetweenLines spacing = Assert.IsType<SpacingBetweenLines>(paragraphProperties.GetFirstChild<SpacingBetweenLines>());
                Assert.Equal("120", spacing.Before!.Value);
                Assert.Equal("240", spacing.After!.Value);
                Assert.Equal(VerticalTextAlignmentValues.Bottom, paragraphProperties.GetFirstChild<TextAlignment>()!.Val!.Value);

                StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(headingStyleAfterReload.StyleRunProperties);
                Assert.NotNull(runProperties.GetFirstChild<Bold>());
                Assert.NotNull(runProperties.GetFirstChild<BoldComplexScript>());
                Assert.Equal(UnderlineValues.Single, runProperties.GetFirstChild<Underline>()!.Val!.Value);
                Assert.Equal("336699", runProperties.GetFirstChild<Color>()!.Val!.Value);
                Assert.Equal("32", runProperties.GetFirstChild<FontSize>()!.Val!.Value);
                Assert.Equal("32", runProperties.GetFirstChild<FontSizeComplexScript>()!.Val!.Value);
                RunFonts runFonts = Assert.IsType<RunFonts>(runProperties.GetFirstChild<RunFonts>());
                Assert.Equal("Courier New", runFonts.Ascii!.Value);
                Assert.Equal("Courier New", runFonts.HighAnsi!.Value);
                Assert.NotNull(runProperties.GetFirstChild<NoProof>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedBuiltInStyleFormattingBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();

            try {
                using WordDocument document = WordDocument.Create();
                WordPartXml.EditStyles(document, styles => {
                    Style headingStyle = styles.Elements<Style>().FirstOrDefault(style => style.StyleId == headingStyleId)
                        ?? new Style { Type = StyleValues.Paragraph, StyleId = headingStyleId };
                    if (headingStyle.Parent == null) {
                        styles.Append(headingStyle);
                    }

                    headingStyle.StyleParagraphProperties = new StyleParagraphProperties(new ParagraphMarkRunProperties(new Bold()));
                    document.AddParagraph("Unsupported built-in style").Style(WordParagraphStyles.Heading1);
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("unsupported paragraph property", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBuiltInStylePaginationFlagsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordPartXml.EditStyles(document, styles => {
                        Style headingStyle = styles.Elements<Style>().FirstOrDefault(style => style.StyleId == headingStyleId)
                            ?? new Style { Type = StyleValues.Paragraph, StyleId = headingStyleId };
                        if (headingStyle.Parent == null) {
                            styles.Append(headingStyle);
                        }

                        headingStyle.StyleParagraphProperties = new StyleParagraphProperties(
                            new KeepLines(),
                            new KeepNext(),
                            new PageBreakBefore(),
                            new WidowControl());
                    });

                    document.AddParagraph("Styled built-in pagination paragraph").Style(WordParagraphStyles.Heading1);

                    document.Save(docPath);
                }

                byte[] tableStream = ReadCompoundStream(File.ReadAllBytes(docPath), "1Table");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x05, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFKeep for built-in Heading style keep-lines.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x06, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFKeepFollow for built-in Heading style keep-next.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x07, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFPageBreakBefore for built-in Heading style page-break-before.");
                Assert.True(
                    ContainsBytePattern(tableStream, 0x31, 0x24, 0x01),
                    "Expected the native DOC stylesheet stream to contain sprmPFWidowControl for built-in Heading style widow control.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Styled built-in pagination paragraph", paragraph.Text);
                Assert.Equal(headingStyleId, paragraph.StyleId);

                Styles stylesAfterReload = WordPartXml.Styles(reloaded);
                Style headingStyleAfterReload = Assert.Single(stylesAfterReload.Elements<Style>(), style => style.StyleId == headingStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(headingStyleAfterReload.StyleParagraphProperties);
                Assert.NotNull(paragraphProperties.GetFirstChild<KeepLines>());
                Assert.NotNull(paragraphProperties.GetFirstChild<KeepNext>());
                Assert.NotNull(paragraphProperties.GetFirstChild<PageBreakBefore>());
                Assert.NotNull(paragraphProperties.GetFirstChild<WidowControl>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomStyleBasedOnFormattedBuiltInStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();
            const string customStyleId = "NativeDocBasedOnHeading";
            const string projectedCustomStyleId = "LegacyDocNativeDOCBasedOnHeading";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordPartXml.EditStyles(document, styles => {
                        Style headingStyle = styles.Elements<Style>().FirstOrDefault(style => style.StyleId == headingStyleId)
                            ?? new Style { Type = StyleValues.Paragraph, StyleId = headingStyleId };
                        if (headingStyle.Parent == null) {
                            styles.Append(headingStyle);
                        }

                        headingStyle.StyleParagraphProperties = new StyleParagraphProperties(
                            new Justification { Val = JustificationValues.Center },
                            new SpacingBetweenLines { Before = "120", After = "240" });
                        headingStyle.StyleRunProperties = new StyleRunProperties(
                            new Bold(),
                            new Color { Val = "336699" },
                            new FontSize { Val = "32" });
                    });

                    var customStyle = new Style { Type = StyleValues.Paragraph, StyleId = customStyleId, CustomStyle = true };
                    customStyle.Append(new StyleName { Val = "Native DOC Based On Heading" });
                    customStyle.Append(new BasedOn { Val = headingStyleId });
                    WordPartXml.EditStyles(document, styles => styles.Append(customStyle));

                    document.AddParagraph("Custom inherits heading").StyleId(customStyleId);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph paragraph = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Custom inherits heading", paragraph.Text);
                Assert.Equal(projectedCustomStyleId, paragraph.StyleId);

                Styles reloadedStyles = WordPartXml.Styles(reloaded);
                Style customStyleAfterReload = Assert.Single(reloadedStyles.Elements<Style>(), style => style.StyleId == projectedCustomStyleId);
                BasedOn customBasedOn = Assert.IsType<BasedOn>(customStyleAfterReload.GetFirstChild<BasedOn>());
                Assert.Equal(headingStyleId, customBasedOn.Val!.Value);

                Style headingStyleAfterReload = Assert.Single(reloadedStyles.Elements<Style>(), style => style.StyleId == headingStyleId);
                StyleParagraphProperties paragraphProperties = Assert.IsType<StyleParagraphProperties>(headingStyleAfterReload.StyleParagraphProperties);
                Assert.Equal(JustificationValues.Center, paragraphProperties.GetFirstChild<Justification>()!.Val!.Value);
                SpacingBetweenLines spacing = Assert.IsType<SpacingBetweenLines>(paragraphProperties.GetFirstChild<SpacingBetweenLines>());
                Assert.Equal("120", spacing.Before!.Value);
                Assert.Equal("240", spacing.After!.Value);

                StyleRunProperties runProperties = Assert.IsType<StyleRunProperties>(headingStyleAfterReload.StyleRunProperties);
                Assert.NotNull(runProperties.GetFirstChild<Bold>());
                Assert.NotNull(runProperties.GetFirstChild<BoldComplexScript>());
                Assert.Equal("336699", runProperties.GetFirstChild<Color>()!.Val!.Value);
                Assert.Equal("32", runProperties.GetFirstChild<FontSize>()!.Val!.Value);
                Assert.Equal("32", runProperties.GetFirstChild<FontSizeComplexScript>()!.Val!.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedBuiltInBaseStyleFormattingBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string headingStyleId = WordParagraphStyles.Heading1.ToStringStyle();
            const string customStyleId = "NativeDocUnsupportedBuiltInBaseStyle";

            try {
                using WordDocument document = WordDocument.Create();
                WordPartXml.EditStyles(document, styles => {
                    Style headingStyle = styles.Elements<Style>().FirstOrDefault(style => style.StyleId == headingStyleId)
                        ?? new Style { Type = StyleValues.Paragraph, StyleId = headingStyleId };
                    if (headingStyle.Parent == null) {
                        styles.Append(headingStyle);
                    }

                    headingStyle.StyleParagraphProperties = new StyleParagraphProperties(new ParagraphMarkRunProperties(new Bold()));
                });

                var customStyle = new Style { Type = StyleValues.Paragraph, StyleId = customStyleId, CustomStyle = true };
                customStyle.Append(new StyleName { Val = "Native DOC Unsupported Built In Base Style" });
                customStyle.Append(new BasedOn { Val = headingStyleId });
                WordPartXml.EditStyles(document, styles => styles.Append(customStyle));
                document.AddParagraph("Unsupported inherited built-in style").StyleId(customStyleId);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("unsupported paragraph property", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSimpleTableAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(2, reloadedTable.Rows.Count);
                Assert.Equal(2, reloadedTable.Rows[0].Cells.Count);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal("B1", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Equal("A2", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Equal("B2", reloadedTable.Rows[1].Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableNormalStyleAsNoOpAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle {
                            Val = "TableNormal"
                        };
                    });
                    table.Rows[0].Cells[0].AddParagraph("Normal", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                WordTableCell cell = Assert.Single(row.Cells);
                Assert.Equal("Normal", cell.Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocImportedPlainTableWithoutDefaultTableGridBorders() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Load(new MemoryStream(LegacyDocTestBuilder.CreateSimpleDocWithTable()))) {
                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell cell = reloadedTable.Rows[0].Cells[0];
                Assert.Equal("A1", cell.Paragraphs[0].Text);
                Assert.Null(cell.Borders.TopStyle);
                Assert.Null(cell.Borders.LeftStyle);
                Assert.Null(cell.Borders.BottomStyle);
                Assert.Null(cell.Borders.RightStyle);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableGridStyleBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[0].Borders.TopStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), reloadedTable.Rows[0].Cells[0].Borders.TopSize);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[0].Borders.RightStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), reloadedTable.Rows[0].Cells[0].Borders.RightSize);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[0].Borders.BottomStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), reloadedTable.Rows[0].Cells[0].Borders.BottomSize);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[1].Cells[1].Borders.BottomStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), reloadedTable.Rows[1].Cells[1].Borders.BottomSize);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleBasedOnTableGridBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocTableGridBased";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC TableGrid Based" });
                    style.Append(new BasedOn { Val = "TableGrid" });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell firstCell = reloadedTable.Rows[0].Cells[0];
                Assert.Equal("A1", firstCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.TopStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), firstCell.Borders.TopSize);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.RightStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), firstCell.Borders.RightSize);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.BottomStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), firstCell.Borders.BottomSize);

                WordTableCell lastCell = reloadedTable.Rows[1].Cells[1];
                Assert.Equal("B2", lastCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.BottomStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), lastCell.Borders.BottomSize);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.RightStyle);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), lastCell.Borders.RightSize);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleBasedOnCustomBorderStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseBorderTable";
            const string childStyleId = "NativeDocInheritedBorderTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Border Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleTableProperties(
                        new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 4U, Space = 0U },
                            new LeftBorder { Val = BorderValues.Single, Color = "0000FF", Size = 4U, Space = 0U },
                            new BottomBorder { Val = BorderValues.Single, Color = "00FF00", Size = 4U, Space = 0U },
                            new RightBorder { Val = BorderValues.Single, Color = "000000", Size = 4U, Space = 0U },
                            new InsideHorizontalBorder { Val = BorderValues.Single, Color = "C0C0C0", Size = 4U, Space = 0U },
                            new InsideVerticalBorder { Val = BorderValues.Single, Color = "808080", Size = 4U, Space = 0U })));

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Border Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });

                    WordPartXml.EditStyles(document, styles => {
                        styles.Append(baseStyle);
                        styles.Append(childStyle);
                    });

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = childStyleId });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell firstCell = reloadedTable.Rows[0].Cells[0];
                Assert.Equal("A1", firstCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), firstCell.Borders.TopColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.LeftStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), firstCell.Borders.LeftColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("C0C0C0"), firstCell.Borders.BottomColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("808080"), firstCell.Borders.RightColor);

                WordTableCell lastCell = reloadedTable.Rows[1].Cells[1];
                Assert.Equal("B2", lastCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("00FF00"), lastCell.Borders.BottomColor);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("000000"), lastCell.Borders.RightColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocPaletteBorderTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Palette Border Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 4U, Space = 0U },
                            new LeftBorder { Val = BorderValues.Single, Color = "0000FF", Size = 4U, Space = 0U },
                            new BottomBorder { Val = BorderValues.Single, Color = "00FF00", Size = 4U, Space = 0U },
                            new RightBorder { Val = BorderValues.Single, Color = "000000", Size = 4U, Space = 0U },
                            new InsideHorizontalBorder { Val = BorderValues.Single, Color = "C0C0C0", Size = 4U, Space = 0U },
                            new InsideVerticalBorder { Val = BorderValues.Single, Color = "808080", Size = 4U, Space = 0U })));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell firstCell = reloadedTable.Rows[0].Cells[0];
                Assert.Equal("A1", firstCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), firstCell.Borders.TopColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.LeftStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), firstCell.Borders.LeftColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("C0C0C0"), firstCell.Borders.BottomColor);
                Assert.Equal(WordBorderStyle.Single, firstCell.Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("808080"), firstCell.Borders.RightColor);

                WordTableCell lastCell = reloadedTable.Rows[1].Cells[1];
                Assert.Equal("B2", lastCell.Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("00FF00"), lastCell.Borders.BottomColor);
                Assert.Equal(WordBorderStyle.Single, lastCell.Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("000000"), lastCell.Borders.RightColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleShadingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocPaletteShadingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Palette Shading Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableCellProperties(
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].ShadingFillColor = OfficeColor.Parse("FF0000");
                    table.Rows[0].Cells[0].AddParagraph("direct", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("styled", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("direct", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal("styled", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocFormattedTableCellRunsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    WordParagraph firstCellParagraph = table.Rows[0].Cells[0].AddParagraph(removeExistingParagraphs: true);
                    firstCellParagraph.AddText("A1").Bold();
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph firstCellRun = reloadedTable.Rows[0].Cells[0].Paragraphs[0];
                WordParagraph secondCellRun = reloadedTable.Rows[0].Cells[1].Paragraphs[0];
                Assert.Equal("A1", firstCellRun.Text);
                Assert.True(firstCellRun.Bold);
                Assert.Equal("B1", secondCellRun.Text);
                Assert.False(secondCellRun.Bold);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellParagraphFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    WordParagraph formatted = table.Rows[0].Cells[0].AddParagraph("Centered", removeExistingParagraphs: true);
                    formatted.Alignment = WordParagraphAlignment.Center;
                    formatted.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
                    formatted.IndentationBefore = global::OfficeIMO.OfficeLength.Points(18D);
                    table.Rows[0].Cells[1].AddParagraph("Plain", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph formattedCellParagraph = reloadedTable.Rows[0].Cells[0].Paragraphs[0];
                WordParagraph plainCellParagraph = reloadedTable.Rows[0].Cells[1].Paragraphs[0];
                Assert.Equal("Centered", formattedCellParagraph.Text);
                Assert.Equal(WordParagraphAlignment.Center, formattedCellParagraph.Alignment);
                Assert.Equal(120, checked((int?)(formattedCellParagraph.LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, checked((int?)(formattedCellParagraph.IndentationBefore?.ToTwips())));
                Assert.Equal("Plain", plainCellParagraph.Text);
                Assert.Null(plainCellParagraph.Alignment);
                Assert.Equal(0, checked((int?)(plainCellParagraph.LineSpacingAfter?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableMarkerParagraphFlags() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph(string.Empty, removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");

                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x16, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFInTable.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x17, 0x24, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmPFTtp.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x49, 0x66, 0x01, 0x00, 0x00, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmPItap with outer-table depth 1.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal(2, row.Cells.Count);
                Assert.Equal("A1", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(string.Empty, row.Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellWidthsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    table.Rows[0].Cells[0].AddParagraph("Narrow", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2880) * 635)));
                    table.Rows[0].Cells[1].AddParagraph("Wide", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0xD6),
                    "Expected the native DOC paragraph property stream to contain sprmTDefTable.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Narrow", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(1440, row.Cells[0].Width?.ToNativeValue());
                Assert.Equal(WordTableWidthKind.Length, row.Cells[0].Width?.Kind);
                Assert.Equal("Wide", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal(2880, row.Cells[1].Width?.ToNativeValue());
                Assert.Equal(WordTableWidthKind.Length, row.Cells[1].Width?.Kind);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableGridColumnWidthsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.GridColumnWidth = new List<int> { 1800, 3600 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
                    foreach (WordTableCell cell in table.Rows[0].Cells) {
                        cell.Width = null;
                    }

                    table.Rows[0].Cells[0].AddParagraph("Grid narrow", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Grid wide", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0xD6),
                    "Expected the native DOC paragraph property stream to contain sprmTDefTable.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Grid narrow", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(1800, row.Cells[0].Width?.ToNativeValue());
                Assert.Equal(WordTableWidthKind.Length, row.Cells[0].Width?.Kind);
                Assert.Equal("Grid wide", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal(3600, row.Cells[1].Width?.ToNativeValue());
                Assert.Equal(WordTableWidthKind.Length, row.Cells[1].Width?.Kind);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableRowHeightAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(36D);
                    table.Rows[0].Cells[0].AddParagraph("Short", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Row", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x07, 0x94),
                    "Expected the native DOC paragraph property stream to contain sprmTDyaRowHeight.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal(720, checked((int?)(row.Height?.ToTwips())));
                TableRowHeight rowHeight = Assert.Single(new TableRow(Encoding.UTF8.GetString(row.RowNode.OuterXml())).TableRowProperties!.Elements<TableRowHeight>());
                Assert.Equal(HeightRuleValues.Exact, rowHeight.HeightType!.Value);
                Assert.Equal("Short", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("Row", row.Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresAutoTableRowHeightAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(36D);
                    table.Rows[0].AddTableRowProperties().WChild("trHeight").SetAttribute(WordXml.W, "hRule", "auto");
                    table.Rows[0].Cells[0].AddParagraph("Auto height", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.False(
                    ContainsBytePattern(wordDocumentStream, 0x07, 0x94),
                    "Expected native DOC save to omit sprmTDyaRowHeight for OpenXML auto table row heights.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Null(checked((int?)(row.Height?.ToTwips())));
                Assert.Equal("Auto height", row.Cells[0].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedTableGridColumnWidthsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                table.GridColumnWidth = new List<int> { short.MaxValue + 1 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
                table.Rows[0].Cells[0].Width = null;
                table.Rows[0].Cells[0].AddParagraph("Too wide", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("table grid column widths", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableRowHeaderAndNoSplitFlagsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Rows[0].RepeatHeaderRowAtTheTopOfEachPage = true;
                    table.Rows[0].AllowRowToBreakAcrossPages = false;
                    table.Rows[0].Cells[0].AddParagraph("Header", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTTableHeader.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x66, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTFCantSplit90.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Header", row.Cells[0].Paragraphs[0].Text);
                Assert.True(row.RepeatHeaderRowAtTheTopOfEachPage);
                Assert.False(row.AllowRowToBreakAcrossPages);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Alignment = WordTableAlignment.Right;
                    table.Rows[0].Cells[0].AddParagraph("Right table", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x8A, 0x54, 0x02, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmTJc with right table alignment.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(WordTableAlignment.Right, reloadedTable.Alignment);
                Assert.Equal("Right table", Assert.Single(reloadedTable.Rows).Cells[0].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableIndentationAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Indented", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    table.Rows[0].Cells[1].AddParagraph("Table", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    table.StyleDetails!.TableIndentation = global::OfficeIMO.OfficeLength.Points(36);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x02, 0xD0, 0x02, 0x70, 0x08, 0x10, 0x0E),
                    "Expected the native DOC table definition to contain left/table cell edges offset by the table indentation.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), reloadedTable.StyleDetails!.TableIndentation);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Indented", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(1440, row.Cells[0].Width?.ToNativeValue());
                Assert.Equal(1440, row.Cells[1].Width?.ToNativeValue());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTablePreferredWidthAndLayoutAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Width = WordTableWidth.Percent((3750) / 50d);
                    table.LayoutMode = WordTableLayoutMode.Fixed;
                    table.Rows[0].Cells[0].AddParagraph("Wide", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Table", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x14, 0xF6, 0x02, 0xA6, 0x0E),
                    "Expected the native DOC paragraph property stream to contain sprmTTableWidth with a 75 percent table width.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x15, 0x36, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmTFAutofit with fixed layout.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(WordTableWidthKind.Percent, reloadedTable.Width?.Kind);
                Assert.Equal(3750, reloadedTable.Width?.ToNativeValue());
                Assert.Equal(WordTableLayoutMode.Fixed, reloadedTable.LayoutMode);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Wide", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("Table", row.Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleLayoutAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocLayoutTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Layout Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableJustification { Val = TableRowAlignmentValues.Right },
                        new TableIndentation { Width = 720, Type = TableWidthUnitValues.Dxa },
                        new TableWidth { Width = "3750", Type = TableWidthUnitValues.Pct },
                        new DocumentFormat.OpenXml.Wordprocessing.TableLayout { Type = TableLayoutValues.Fixed }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable styledTable = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    styledTable.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    styledTable.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    styledTable.Rows[0].Cells[0].AddParagraph("Styled layout", removeExistingParagraphs: true);
                    styledTable.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1440) * 635)));
                    styledTable.Rows[0].Cells[1].AddParagraph("Table", removeExistingParagraphs: true);

                    WordTable directTable = document.AddTable(1, 1, WordTableStyle.TableNormal);
                    directTable.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    directTable.Alignment = WordTableAlignment.Center;
                    directTable.StyleDetails!.TableIndentation = global::OfficeIMO.OfficeLength.Points(12);
                    directTable.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2160) * 635)));
                    directTable.LayoutMode = WordTableLayoutMode.AutoFit;
                    directTable.Rows[0].Cells[0].AddParagraph("Direct layout", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x14, 0xF6, 0x02, 0xA6, 0x0E),
                    "Expected the native DOC paragraph property stream to contain sprmTTableWidth from the table style.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x15, 0x36, 0x00),
                    "Expected the native DOC paragraph property stream to contain sprmTFAutofit from the table style.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Tables.Count);

                WordTable styledReloaded = reloaded.Tables[0];
                Assert.Equal(WordTableAlignment.Right, styledReloaded.Alignment);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), styledReloaded.StyleDetails!.TableIndentation);
                Assert.Equal(WordTableWidthKind.Percent, styledReloaded.Width?.Kind);
                Assert.Equal(3750, styledReloaded.Width?.ToNativeValue());
                Assert.Equal(WordTableLayoutMode.Fixed, styledReloaded.LayoutMode);
                WordTableRow styledRow = Assert.Single(styledReloaded.Rows);
                Assert.Equal("Styled layout", styledRow.Cells[0].Paragraphs[0].Text);
                Assert.Equal(1440, styledRow.Cells[0].Width?.ToNativeValue());
                Assert.Equal("Table", styledRow.Cells[1].Paragraphs[0].Text);
                Assert.Equal(1440, styledRow.Cells[1].Width?.ToNativeValue());

                WordTable directReloaded = reloaded.Tables[1];
                Assert.Equal(WordTableAlignment.Center, directReloaded.Alignment);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), directReloaded.StyleDetails!.TableIndentation);
                Assert.Equal(WordTableWidthKind.Length, directReloaded.Width?.Kind);
                Assert.Equal(2160, directReloaded.Width?.ToNativeValue());
                Assert.Equal(WordTableLayoutMode.AutoFit, directReloaded.LayoutMode);
                WordTableRow directRow = Assert.Single(directReloaded.Rows);
                Assert.Equal("Direct layout", directRow.Cells[0].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHorizontalMergedTableCellsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Merged", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph(string.Empty, removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].MergeHorizontally(1);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0xD6),
                    "Expected the native DOC paragraph property stream to contain sprmTDefTable.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Merged", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordCellMerge.Restart, row.Cells[0].HorizontalMerge);
                Assert.Equal(WordCellMerge.Continue, row.Cells[1].HorizontalMerge);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocVerticalMergedTableCellsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Merged", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph(string.Empty, removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].MergeVertically(1);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0xD6),
                    "Expected the native DOC paragraph property stream to contain sprmTDefTable.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(2, reloadedTable.Rows.Count);
                Assert.Equal("Merged", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordCellMerge.Restart, reloadedTable.Rows[0].Cells[0].VerticalMerge);
                Assert.Equal(WordCellMerge.Continue, reloadedTable.Rows[1].Cells[0].VerticalMerge);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_TreatsOmittedVerticalMergeValueAsContinuation() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Merged", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph(string.Empty, removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].MergeVertically(1);
                    table.Rows[1].Cells[0].Edit(c => c.TableCellProperties!.VerticalMerge!.Val = null);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(WordCellMerge.Restart, reloadedTable.Rows[0].Cells[0].VerticalMerge);
                Assert.Equal(WordCellMerge.Continue, reloadedTable.Rows[1].Cells[0].VerticalMerge);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellVerticalAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 3, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Top", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Center", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Center;
                    table.Rows[0].Cells[2].AddParagraph("Bottom", removeExistingParagraphs: true);
                    table.Rows[0].Cells[2].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x80, 0x00),
                    "Expected the native DOC table cell descriptor to contain center vertical alignment flags.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x00, 0x01),
                    "Expected the native DOC table cell descriptor to contain bottom vertical alignment flags.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Top", row.Cells[0].Paragraphs[0].Text);
                Assert.Null(row.Cells[0].VerticalAlignment);
                Assert.Equal("Center", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal(OfficeTextVerticalAlignment.Center, row.Cells[1].VerticalAlignment);
                Assert.Equal("Bottom", row.Cells[2].Paragraphs[0].Text);
                Assert.Equal(OfficeTextVerticalAlignment.Bottom, row.Cells[2].VerticalAlignment);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellTextLayoutFlagsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Fit", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].FitText = true;
                    table.Rows[0].Cells[0].HideMark = true;
                    table.Rows[0].Cells[1].AddParagraph("No wrap", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].WrapText = false;

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x00, 0x50),
                    "Expected the native DOC table cell descriptor to contain the combined fit-text and hide-mark flags.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x00, 0x20),
                    "Expected the native DOC table cell descriptor to contain the no-wrap flag.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Fit", row.Cells[0].Paragraphs[0].Text);
                Assert.True(row.Cells[0].FitText);
                Assert.True(row.Cells[0].WrapText);
                Assert.True(row.Cells[0].HideMark);
                Assert.Equal("No wrap", row.Cells[1].Paragraphs[0].Text);
                Assert.False(row.Cells[1].FitText);
                Assert.False(row.Cells[1].WrapText);
                Assert.False(row.Cells[1].HideMark);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellTextDirectionsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 4, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Clockwise", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].TextDirection = WordTextDirection.TopToBottomRightToLeft;
                    table.Rows[0].Cells[1].AddParagraph("Counter", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].TextDirection = WordTextDirection.BottomToTopLeftToRight;
                    table.Rows[0].Cells[2].AddParagraph("Asian", removeExistingParagraphs: true);
                    table.Rows[0].Cells[2].TextDirection = WordTextDirection.LeftToRightTopToBottomRotated;
                    table.Rows[0].Cells[3].AddParagraph("Mixed", removeExistingParagraphs: true);
                    table.Rows[0].Cells[3].TextDirection = WordTextDirection.TopToBottomRightToLeftRotated;

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x00),
                    "Expected the native DOC table cell descriptor to contain the clockwise text-flow flag.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x0C, 0x00),
                    "Expected the native DOC table cell descriptor to contain the counter-clockwise text-flow flag.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x10, 0x00),
                    "Expected the native DOC table cell descriptor to contain the East Asian rotated text-flow flag.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x14, 0x00),
                    "Expected the native DOC table cell descriptor to contain the rotated East Asian text-flow flag.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Clockwise", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordTextDirection.TopToBottomRightToLeft, row.Cells[0].TextDirection);
                Assert.Equal("Counter", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal(WordTextDirection.BottomToTopLeftToRight, row.Cells[1].TextDirection);
                Assert.Equal("Asian", row.Cells[2].Paragraphs[0].Text);
                Assert.Equal(WordTextDirection.LeftToRightTopToBottomRotated, row.Cells[2].TextDirection);
                Assert.Equal("Mixed", row.Cells[3].Paragraphs[0].Text);
                Assert.Equal(WordTextDirection.TopToBottomRightToLeftRotated, row.Cells[3].TextDirection);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellMarginsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Default sides", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].MarginTop = global::OfficeIMO.OfficeLength.Points(6D);
                    table.Rows[0].Cells[0].MarginBottom = global::OfficeIMO.OfficeLength.Points(8D);
                    table.Rows[0].Cells[1].AddParagraph("Specific sides", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].MarginLeft = global::OfficeIMO.OfficeLength.Points(12D);
                    table.Rows[0].Cells[1].MarginRight = global::OfficeIMO.OfficeLength.Points(15D);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x32, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellPadding.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Default sides", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(row.Cells[0].MarginTop?.ToTwips())));
                Assert.Equal((short)108, checked((short?)(row.Cells[0].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(row.Cells[0].MarginBottom?.ToTwips())));
                Assert.Equal((short)108, checked((short?)(row.Cells[0].MarginRight?.ToTwips())));
                Assert.Equal("Specific sides", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal((short)0, checked((short?)(row.Cells[1].MarginTop?.ToTwips())));
                Assert.Equal((short)240, checked((short?)(row.Cells[1].MarginLeft?.ToTwips())));
                Assert.Equal((short)0, checked((short?)(row.Cells[1].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(row.Cells[1].MarginRight?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableDefaultCellMarginsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.StyleDetails!.MarginDefaultTop = global::OfficeIMO.OfficeLength.Points(6);
                    table.StyleDetails.MarginDefaultLeft = global::OfficeIMO.OfficeLength.Points(9);
                    table.StyleDetails.MarginDefaultBottom = global::OfficeIMO.OfficeLength.Points(8);
                    table.StyleDetails.MarginDefaultRight = global::OfficeIMO.OfficeLength.Points(15);
                    table.Rows[0].Cells[0].AddParagraph("Defaults", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Override", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].MarginLeft = global::OfficeIMO.OfficeLength.Points(12D);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x34, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellPaddingDefault.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x32, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellPadding for the cell override.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Defaults", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(row.Cells[0].MarginTop?.ToTwips())));
                Assert.Equal((short)180, checked((short?)(row.Cells[0].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(row.Cells[0].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(row.Cells[0].MarginRight?.ToTwips())));
                Assert.Equal("Override", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(row.Cells[1].MarginTop?.ToTwips())));
                Assert.Equal((short)240, checked((short?)(row.Cells[1].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(row.Cells[1].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(row.Cells[1].MarginRight?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points(12);
                    table.Rows[0].Cells[0].AddParagraph("Spaced A", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Spaced B", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x33, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellSpacingDefault.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), reloadedTable.StyleDetails!.CellSpacing);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Spaced A", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("Spaced B", row.Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleMarginsAndSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocDefaultMarginSpacingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Default Margin Spacing Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableCellMarginDefault(
                            new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                            new TableCellLeftMargin { Width = 180, Type = TableWidthValues.Dxa },
                            new BottomMargin { Width = "160", Type = TableWidthUnitValues.Dxa },
                            new TableCellRightMargin { Width = 300, Type = TableWidthValues.Dxa }),
                        new TableCellSpacing { Width = "240", Type = TableWidthUnitValues.Dxa }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable styledTable = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    styledTable.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    styledTable.Rows[0].Cells[0].AddParagraph("Styled defaults", removeExistingParagraphs: true);
                    styledTable.Rows[0].Cells[1].AddParagraph("Styled override", removeExistingParagraphs: true);
                    styledTable.Rows[0].Cells[1].MarginLeft = global::OfficeIMO.OfficeLength.Points(12D);

                    WordTable directSpacingTable = document.AddTable(1, 1, WordTableStyle.TableNormal);
                    directSpacingTable.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableCellSpacing = new TableCellSpacing {
                            Width = "80",
                            Type = TableWidthUnitValues.Dxa
                        };
                    });
                    directSpacingTable.Rows[0].Cells[0].AddParagraph("Direct spacing", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x34, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellPaddingDefault from the table style.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x33, 0xD6, 0x06),
                    "Expected the native DOC paragraph property stream to contain sprmTCellSpacingDefault from the table style.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Tables.Count);

                WordTable styledReloaded = reloaded.Tables[0];
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(12), styledReloaded.StyleDetails!.CellSpacing);
                WordTableRow styledRow = Assert.Single(styledReloaded.Rows);
                Assert.Equal("Styled defaults", styledRow.Cells[0].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(styledRow.Cells[0].MarginTop?.ToTwips())));
                Assert.Equal((short)180, checked((short?)(styledRow.Cells[0].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(styledRow.Cells[0].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(styledRow.Cells[0].MarginRight?.ToTwips())));
                Assert.Equal("Styled override", styledRow.Cells[1].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(styledRow.Cells[1].MarginTop?.ToTwips())));
                Assert.Equal((short)240, checked((short?)(styledRow.Cells[1].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(styledRow.Cells[1].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(styledRow.Cells[1].MarginRight?.ToTwips())));

                WordTable directSpacingReloaded = reloaded.Tables[1];
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(4), directSpacingReloaded.StyleDetails!.CellSpacing);
                WordTableRow directRow = Assert.Single(directSpacingReloaded.Rows);
                Assert.Equal("Direct spacing", directRow.Cells[0].Paragraphs[0].Text);
                Assert.Equal((short)120, checked((short?)(directRow.Cells[0].MarginTop?.ToTwips())));
                Assert.Equal((short)180, checked((short?)(directRow.Cells[0].MarginLeft?.ToTwips())));
                Assert.Equal((short)160, checked((short?)(directRow.Cells[0].MarginBottom?.ToTwips())));
                Assert.Equal((short)300, checked((short?)(directRow.Cells[0].MarginRight?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_PreservesZeroAutoTableCellSpacingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Edit(t => {
                        t.TableProperties!.TableCellSpacing = new TableCellSpacing {
                            Type = TableWidthUnitValues.Auto,
                            Width = "0"
                        };
                    });
                    table.Rows[0].Cells[0].AddParagraph("No spacing", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x33, 0xD6, 0x06),
                    "Expected native DOC save to preserve explicit zero spacing as sprmTCellSpacingDefault.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0), reloadedTable.StyleDetails!.CellSpacing);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("No spacing", row.Cells[0].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellShadingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Red", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].ShadingFillColor = OfficeColor.Parse("FF0000");
                    table.Rows[0].Cells[1].AddParagraph("Plain", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x09, 0xD6, 0x04, 0xC0, 0x00, 0xFF, 0xFF),
                    "Expected the native DOC paragraph property stream to contain sprmTDefTableShd80.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Red", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), row.Cells[0].ShadingFillColor);
                Assert.Equal("Plain", row.Cells[1].Paragraphs[0].Text);
                Assert.Null(row.Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Border", removeExistingParagraphs: true);
                    table.Rows[0].Cells[0].Borders.TopStyle = WordBorderStyle.Single;
                    table.Rows[0].Cells[0].Borders.TopColor = OfficeColor.Parse("FF0000");
                    table.Rows[0].Cells[0].Borders.TopSize = global::OfficeIMO.OfficeLength.Points(0.5);
                    table.Rows[0].Cells[0].Borders.TopSpace = global::OfficeIMO.OfficeLength.Points(2);
                    table.Rows[0].Cells[1].AddParagraph("Cell", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].Borders.RightStyle = WordBorderStyle.Double;
                    table.Rows[0].Cells[1].Borders.RightColor = OfficeColor.Parse("0000FF");
                    table.Rows[0].Cells[1].Borders.RightSize = global::OfficeIMO.OfficeLength.Points(1);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x01, 0x06, 0x02),
                    "Expected the native DOC table definition to contain a red single top BRC80 border.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0x03, 0x02, 0x00),
                    "Expected the native DOC table definition to contain a blue double right BRC80 border.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Border", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, row.Cells[0].Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), row.Cells[0].Borders.TopColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), row.Cells[0].Borders.TopSize);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(2), row.Cells[0].Borders.TopSpace);
                Assert.Equal("Cell", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Double, row.Cells[1].Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), row.Cells[1].Borders.RightColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), row.Cells[1].Borders.RightSize);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableBordersAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);
                    table.Edit(t => {
                        t.TableProperties!.TableBorders = new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 4U, Space = 1U },
                            new BottomBorder { Val = BorderValues.Dotted, Color = "000000", Size = 5U },
                            new InsideHorizontalBorder { Val = BorderValues.Dashed, Color = "00FF00", Size = 6U },
                            new InsideVerticalBorder { Val = BorderValues.Double, Color = "0000FF", Size = 8U });
                    });

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x01, 0x06, 0x01),
                    "Expected the native DOC table definition to contain a red single table top BRC80 border.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x06, 0x07, 0x04, 0x00),
                    "Expected the native DOC table definition to contain a green dashed inside-horizontal BRC80 border.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x08, 0x03, 0x02, 0x00),
                    "Expected the native DOC table definition to contain a blue double inside-vertical BRC80 border.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x05, 0x06, 0x01, 0x00),
                    "Expected the native DOC table definition to contain a black dotted table bottom BRC80 border.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[0].Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].Borders.TopColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5), reloadedTable.Rows[0].Cells[0].Borders.TopSize);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), reloadedTable.Rows[0].Cells[0].Borders.TopSpace);
                Assert.Equal(WordBorderStyle.Double, reloadedTable.Rows[0].Cells[0].Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), reloadedTable.Rows[0].Cells[0].Borders.RightColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), reloadedTable.Rows[0].Cells[0].Borders.RightSize);
                Assert.Equal(WordBorderStyle.Dashed, reloadedTable.Rows[0].Cells[0].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[0].Cells[0].Borders.BottomColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.75), reloadedTable.Rows[0].Cells[0].Borders.BottomSize);
                Assert.Equal(WordBorderStyle.Dotted, reloadedTable.Rows[1].Cells[0].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("000000"), reloadedTable.Rows[1].Cells[0].Borders.BottomColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.625), reloadedTable.Rows[1].Cells[0].Borders.BottomSize);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_PreservesExplicitNilTableCellBorderOverInheritedTableBorder() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("NoTop", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Inherited", removeExistingParagraphs: true);
                    table.Edit(t => {
                        t.TableProperties!.TableBorders = new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 4U },
                            new BottomBorder { Val = BorderValues.Single, Color = "0000FF", Size = 4U });
                    });
                    table.Rows[0].Cells[0].Borders.TopStyle = WordBorderStyle.Nil;

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("NoTop", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Nil, reloadedTable.Rows[0].Cells[0].Borders.TopStyle);
                Assert.Equal("Inherited", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[1].Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].Borders.TopColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnacceptedApproximateTableCellShadingColorBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                table.Rows[0].Cells[0].AddParagraph("Custom", removeExistingParagraphs: true);
                table.Rows[0].Cells[0].ShadingFillColor = OfficeColor.Parse("336699");

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains(exception.Report.Diagnostics, finding =>
                    finding.Code == "word-doc-color-approximated" && finding.LossKind == OfficeConversionLossKind.Approximation);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleCellFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstRowVisualTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Row Visual Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableStyleRowBandSize { Val = 1 },
                        new TableStyleColumnBandSize { Val = 1 }));

                    TableStyleConditionalFormattingTableCellProperties firstRowCellProperties = new TableStyleConditionalFormattingTableCellProperties(
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" },
                        new TableCellBorders(
                            new BottomBorder {
                                Val = BorderValues.Double,
                                Color = "0000FF",
                                Size = 8U,
                                Space = 1U
                            }));
                    style.Append(new TableStyleProperties(firstRowCellProperties) { Type = TableStyleOverrideValues.FirstRow });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(WordBorderStyle.Double, reloadedTable.Rows[0].Cells[0].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), reloadedTable.Rows[0].Cells[0].Borders.BottomColor);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), reloadedTable.Rows[0].Cells[0].Borders.BottomSize);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), reloadedTable.Rows[0].Cells[0].Borders.BottomSpace);
                Assert.Equal("B1", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Equal(WordBorderStyle.Double, reloadedTable.Rows[0].Cells[1].Borders.BottomStyle);
                Assert.Equal("A2", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Null(reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[1].Cells[0].Borders.BottomStyle);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleTableFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstColumnVisualTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Column Visual Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });

                    var firstColumnTableProperties = new TableStyleConditionalFormattingTableProperties(
                        new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 4U },
                            new BottomBorder { Val = BorderValues.Double, Color = "0000FF", Size = 8U },
                            new RightBorder { Val = BorderValues.Dotted, Color = "000000", Size = 5U },
                            new InsideHorizontalBorder { Val = BorderValues.Dashed, Color = "00FF00", Size = 6U }));
                    style.Append(new TableStyleProperties(firstColumnTableProperties,
                        new TableStyleConditionalFormattingTableCellProperties(new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" })) {
                        Type = TableStyleOverrideValues.FirstColumn
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = false, LastRow = false, FirstColumn = true, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(WordBorderStyle.Single, reloadedTable.Rows[0].Cells[0].Borders.TopStyle);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].Borders.TopColor);
                Assert.Equal(WordBorderStyle.Dashed, reloadedTable.Rows[0].Cells[0].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[0].Cells[0].Borders.BottomColor);
                Assert.Equal(WordBorderStyle.Dotted, reloadedTable.Rows[0].Cells[0].Borders.RightStyle);
                Assert.Equal(OfficeColor.Parse("000000"), reloadedTable.Rows[0].Cells[0].Borders.RightColor);
                Assert.Equal("A2", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FFFF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal(WordBorderStyle.Double, reloadedTable.Rows[1].Cells[0].Borders.BottomStyle);
                Assert.Equal(OfficeColor.Parse("0000FF"), reloadedTable.Rows[1].Cells[0].Borders.BottomColor);
                Assert.Equal("B1", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Null(reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[0].Cells[1].Borders.TopStyle);
                Assert.Null(reloadedTable.Rows[0].Cells[1].Borders.RightStyle);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleCellLayoutAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstRowCellLayoutTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Row Cell Layout Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });

                    var firstRowCellProperties = new TableStyleConditionalFormattingTableCellProperties(
                        new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Bottom },
                        new TextDirection { Val = TextDirectionValues.TopToBottomRightToLeft },
                        new TableCellFitText(),
                        new NoWrap(),
                        new HideMark(),
                        new TableCellMargin(
                            new TopMargin { Width = "120", Type = TableWidthUnitValues.Dxa },
                            new LeftMargin { Width = "180", Type = TableWidthUnitValues.Dxa }));
                    style.Append(new TableStyleProperties(firstRowCellProperties) { Type = TableStyleOverrideValues.FirstRow });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Center;
                    table.Rows[0].Cells[1].MarginLeft = global::OfficeIMO.OfficeLength.Points(18D);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell firstStyledCell = reloadedTable.Rows[0].Cells[0];
                Assert.Equal("A1", firstStyledCell.Paragraphs[0].Text);
                Assert.Equal(OfficeTextVerticalAlignment.Bottom, firstStyledCell.VerticalAlignment);
                Assert.Equal(WordTextDirection.TopToBottomRightToLeft, firstStyledCell.TextDirection);
                Assert.True(firstStyledCell.FitText);
                Assert.False(firstStyledCell.WrapText);
                Assert.True(firstStyledCell.HideMark);
                Assert.Equal((short)120, checked((short?)(firstStyledCell.MarginTop?.ToTwips())));
                Assert.Equal((short)180, checked((short?)(firstStyledCell.MarginLeft?.ToTwips())));

                WordTableCell directOverrideCell = reloadedTable.Rows[0].Cells[1];
                Assert.Equal("B1", directOverrideCell.Paragraphs[0].Text);
                Assert.Equal(OfficeTextVerticalAlignment.Center, directOverrideCell.VerticalAlignment);
                Assert.Equal((short)120, checked((short?)(directOverrideCell.MarginTop?.ToTwips())));
                Assert.Equal((short)360, checked((short?)(directOverrideCell.MarginLeft?.ToTwips())));

                WordTableCell untouchedCell = reloadedTable.Rows[1].Cells[0];
                Assert.Equal("A2", untouchedCell.Paragraphs[0].Text);
                Assert.Null(untouchedCell.VerticalAlignment);
                Assert.Null(untouchedCell.TextDirection);
                Assert.False(untouchedCell.FitText);
                Assert.True(untouchedCell.WrapText);
                Assert.False(untouchedCell.HideMark);
                Assert.Equal((short)0, checked((short?)(untouchedCell.MarginTop?.ToTwips())));
                Assert.Equal((short)108, checked((short?)(untouchedCell.MarginLeft?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleRunFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstRowRunFormattingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Row Run Formatting Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    var firstRowRunProperties = new StyleRunProperties(
                        new Bold(),
                        new Color { Val = "FF0000" },
                        new FontSize { Val = "28" });
                    style.Append(new TableStyleProperties(firstRowRunProperties) { Type = TableStyleOverrideValues.FirstRow });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    WordParagraph directOverride = table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    directOverride.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Bold = new Bold { Val = false };
                        r.RunProperties.Italic = new Italic();
                        r.RunProperties.Color = new Color { Val = "0000FF" };
                    });
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph firstStyled = reloadedTable.Rows[0].Cells[0].Paragraphs[0];
                Assert.Equal("A1", firstStyled.Text);
                Assert.True(firstStyled.Bold);
                Assert.False(firstStyled.Italic);
                Assert.Equal(OfficeColor.Parse("FF0000"), firstStyled.Color);
                Assert.Equal(14, firstStyled.FontSize?.ToPoints());

                WordParagraph directStyled = reloadedTable.Rows[0].Cells[1].Paragraphs[0];
                Assert.Equal("B1", directStyled.Text);
                Assert.False(directStyled.Bold);
                Assert.True(directStyled.Italic);
                Assert.Equal(OfficeColor.Parse("0000FF"), directStyled.Color);
                Assert.Equal(14, directStyled.FontSize?.ToPoints());

                WordParagraph unstyled = reloadedTable.Rows[1].Cells[0].Paragraphs[0];
                Assert.Equal("A2", unstyled.Text);
                Assert.False(unstyled.Bold);
                Assert.False(unstyled.Italic);
                Assert.Null(unstyled.Color);
                Assert.Null(unstyled.FontSize?.ToPoints());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleBaseRunFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstRowBaseRunFormattingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Row Base Run Formatting Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    var firstRowRunProperties = new RunPropertiesBaseStyle(
                        new Bold(),
                        new Color { Val = "FF0000" },
                        new FontSize { Val = "28" });
                    style.Append(new TableStyleProperties(firstRowRunProperties) { Type = TableStyleOverrideValues.FirstRow });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    WordParagraph directOverride = table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    directOverride.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Bold = new Bold { Val = false };
                        r.RunProperties.Italic = new Italic();
                        r.RunProperties.Color = new Color { Val = "0000FF" };
                    });
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph firstStyled = reloadedTable.Rows[0].Cells[0].Paragraphs[0];
                Assert.Equal("A1", firstStyled.Text);
                Assert.True(firstStyled.Bold);
                Assert.False(firstStyled.Italic);
                Assert.Equal(OfficeColor.Parse("FF0000"), firstStyled.Color);
                Assert.Equal(14, firstStyled.FontSize?.ToPoints());

                WordParagraph directStyled = reloadedTable.Rows[0].Cells[1].Paragraphs[0];
                Assert.Equal("B1", directStyled.Text);
                Assert.False(directStyled.Bold);
                Assert.True(directStyled.Italic);
                Assert.Equal(OfficeColor.Parse("0000FF"), directStyled.Color);
                Assert.Equal(14, directStyled.FontSize?.ToPoints());

                WordParagraph unstyled = reloadedTable.Rows[1].Cells[0].Paragraphs[0];
                Assert.Equal("A2", unstyled.Text);
                Assert.False(unstyled.Bold);
                Assert.False(unstyled.Italic);
                Assert.Null(unstyled.Color);
                Assert.Null(unstyled.FontSize?.ToPoints());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleParagraphFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocFirstRowParagraphFormattingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC First Row Paragraph Formatting Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    var firstRowParagraphProperties = new StyleParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "120" },
                        new Indentation { Left = "360" });
                    style.Append(new TableStyleProperties(firstRowParagraphProperties) { Type = TableStyleOverrideValues.FirstRow });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    WordParagraph directOverride = table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    directOverride.Alignment = WordParagraphAlignment.Right;
                    directOverride.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph firstStyled = reloadedTable.Rows[0].Cells[0].Paragraphs[0];
                Assert.Equal("A1", firstStyled.Text);
                Assert.Equal(WordParagraphAlignment.Center, firstStyled.Alignment);
                Assert.Equal(120, checked((int?)(firstStyled.LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, checked((int?)(firstStyled.IndentationBefore?.ToTwips())));

                WordParagraph directStyled = reloadedTable.Rows[0].Cells[1].Paragraphs[0];
                Assert.Equal("B1", directStyled.Text);
                Assert.Equal(WordParagraphAlignment.Right, directStyled.Alignment);
                Assert.Equal(240, checked((int?)(directStyled.LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, checked((int?)(directStyled.IndentationBefore?.ToTwips())));

                WordParagraph unstyled = reloadedTable.Rows[1].Cells[0].Paragraphs[0];
                Assert.Equal("A2", unstyled.Text);
                Assert.Null(unstyled.Alignment);
                Assert.Null(checked((int?)(unstyled.LineSpacingAfter?.ToTwips())));
                Assert.Null(checked((int?)(unstyled.IndentationBefore?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBandedConditionalTableStylesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocBandedVisualTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Banded Visual Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableStyleRowBandSize { Val = 1 },
                        new TableStyleColumnBandSize { Val = 1 }));
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.Band1Horizontal
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" })) {
                        Type = TableStyleOverrideValues.Band2Horizontal
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Bottom })) {
                        Type = TableStyleOverrideValues.Band1Vertical
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(new NoWrap())) {
                        Type = TableStyleOverrideValues.Band2Vertical
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(3, 3, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook {
                            FirstRow = false,
                            LastRow = false,
                            FirstColumn = false,
                            LastColumn = false,
                            NoHorizontalBand = false,
                            NoVerticalBand = false
                        };
                    });

                    for (int row = 0; row < table.Rows.Count; row++) {
                        for (int column = 0; column < table.Rows[row].Cells.Count; column++) {
                            table.Rows[row].Cells[column].AddParagraph($"R{row + 1}C{column + 1}", removeExistingParagraphs: true);
                        }
                    }

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("R1C1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[2].Cells[0].ShadingFillColor);

                Assert.Equal(OfficeTextVerticalAlignment.Bottom, reloadedTable.Rows[0].Cells[0].VerticalAlignment);
                Assert.False(reloadedTable.Rows[0].Cells[1].WrapText);
                Assert.Equal(OfficeTextVerticalAlignment.Bottom, reloadedTable.Rows[0].Cells[2].VerticalAlignment);
                Assert.Equal(OfficeTextVerticalAlignment.Bottom, reloadedTable.Rows[1].Cells[0].VerticalAlignment);
                Assert.False(reloadedTable.Rows[1].Cells[1].WrapText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCompactTableLookMaskAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocCompactTableLook";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Compact Table Look" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { Val = "0020" };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Equal("A2", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Null(reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[1].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCornerConditionalTableStylesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocCornerVisualTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Corner Visual Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "0000FF" })) {
                        Type = TableStyleOverrideValues.NorthWestCell
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" })) {
                        Type = TableStyleOverrideValues.FirstColumn
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook {
                            FirstRow = true,
                            LastRow = false,
                            FirstColumn = true,
                            LastColumn = false,
                            NoHorizontalBand = true,
                            NoVerticalBand = true
                        };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("0000FF"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Null(reloadedTable.Rows[1].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocLastRowColumnCornerStylesFromCompactMaskAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocLastCornerVisualTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Last Corner Visual Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "0000FF" })) {
                        Type = TableStyleOverrideValues.SouthEastCell
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                        Type = TableStyleOverrideValues.LastRow
                    });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableCellProperties(
                            new Shading { Val = ShadingPatternValues.Clear, Fill = "00FF00" })) {
                        Type = TableStyleOverrideValues.LastColumn
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 2, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { Val = "0140" };
                    });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
                    table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Null(reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("00FF00"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[1].Cells[0].ShadingFillColor);
                Assert.Equal(OfficeColor.Parse("0000FF"), reloadedTable.Rows[1].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksMalformedTableLookMaskBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocMalformedTableLook";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Malformed Table Look" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                    Type = TableStyleOverrideValues.FirstRow
                });
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                table.Edit(t => {
                    t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    t.TableProperties.TableLook = new TableLook { Val = "not-hex" };
                });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("table look", exception.Message.ToLowerInvariant());
                Assert.Contains("hexadecimal", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedTableLookMaskBitsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnsupportedTableLookBits";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unsupported Table Look Bits" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(
                        new Shading { Val = ShadingPatternValues.Clear, Fill = "FF0000" })) {
                    Type = TableStyleOverrideValues.FirstRow
                });
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                table.Edit(t => {
                    t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    t.TableProperties.TableLook = new TableLook { Val = "0800" };
                });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("table look", exception.Message.ToLowerInvariant());
                Assert.Contains("0x0800", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocConditionalTableStyleRowFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocConditionalTableStyleRowFormatting";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Conditional Table Style Row Formatting" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableRowProperties(
                            new TableRowHeight { Val = 720U, HeightType = HeightRuleValues.Exact },
                            new CantSplit(),
                            new TableHeader())) {
                        Type = TableStyleOverrideValues.FirstRow
                    });
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(2, 1, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("Styled header", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("Styled body", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTTableHeader from first-row conditional table style row formatting.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x66, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTFCantSplit90 from first-row conditional table style row formatting.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x07, 0x94),
                    "Expected the native DOC paragraph property stream to contain sprmTDyaRowHeight from first-row conditional table style row formatting.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(2, reloadedTable.Rows.Count);
                Assert.Equal("Styled header", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(720, checked((int?)(reloadedTable.Rows[0].Height?.ToTwips())));
                Assert.True(reloadedTable.Rows[0].RepeatHeaderRowAtTheTopOfEachPage);
                Assert.False(reloadedTable.Rows[0].AllowRowToBreakAcrossPages);
                Assert.Equal("Styled body", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Null(checked((int?)(reloadedTable.Rows[1].Height?.ToTwips())));
                Assert.False(reloadedTable.Rows[1].RepeatHeaderRowAtTheTopOfEachPage);
                Assert.True(reloadedTable.Rows[1].AllowRowToBreakAcrossPages);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocInheritedConditionalTableStyleRowFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseConditionalTableStyleRowFormatting";
            const string childStyleId = "NativeDocInheritedConditionalTableStyleRowFormatting";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Conditional Table Style Row Formatting" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new TableStyleProperties(
                        new TableStyleConditionalFormattingTableRowProperties(
                            new TableRowHeight { Val = 720U, HeightType = HeightRuleValues.Exact },
                            new CantSplit(),
                            new TableHeader())) {
                        Type = TableStyleOverrideValues.FirstRow
                    });

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Conditional Table Style Row Formatting" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });

                    WordPartXml.EditStyles(document, styles => {
                        styles.Append(baseStyle);
                        styles.Append(childStyle);
                    });

                    WordTable table = document.AddTable(2, 1, WordTableStyle.TableNormal);
                    table.Edit(t => {
                        t.TableProperties!.TableStyle = new TableStyle { Val = childStyleId };
                        t.TableProperties.TableLook = new TableLook { FirstRow = true };
                    });
                    table.Rows[0].Cells[0].AddParagraph("Inherited header", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("Inherited body", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                byte[] wordDocumentStream = ReadCompoundStream(File.ReadAllBytes(docPath), "WordDocument");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x04, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTTableHeader from inherited first-row conditional table style row formatting.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x66, 0x34, 0x01),
                    "Expected the native DOC paragraph property stream to contain sprmTFCantSplit90 from inherited first-row conditional table style row formatting.");
                Assert.True(
                    ContainsBytePattern(wordDocumentStream, 0x07, 0x94),
                    "Expected the native DOC paragraph property stream to contain sprmTDyaRowHeight from inherited first-row conditional table style row formatting.");

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(2, reloadedTable.Rows.Count);
                Assert.Equal("Inherited header", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(720, checked((int?)(reloadedTable.Rows[0].Height?.ToTwips())));
                Assert.True(reloadedTable.Rows[0].RepeatHeaderRowAtTheTopOfEachPage);
                Assert.False(reloadedTable.Rows[0].AllowRowToBreakAcrossPages);
                Assert.Equal("Inherited body", reloadedTable.Rows[1].Cells[0].Paragraphs[0].Text);
                Assert.Null(checked((int?)(reloadedTable.Rows[1].Height?.ToTwips())));
                Assert.False(reloadedTable.Rows[1].RepeatHeaderRowAtTheTopOfEachPage);
                Assert.True(reloadedTable.Rows[1].AllowRowToBreakAcrossPages);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksConditionalTableStyleRowFormattingOnColumnRegionBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnsupportedConditionalTableStyleRowRegion";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unsupported Conditional Table Style Row Region" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new TableStyleProperties(
                    new TableStyleConditionalFormattingTableRowProperties(
                        new CantSplit())) {
                    Type = TableStyleOverrideValues.FirstColumn
                });
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                table.Edit(t => {
                    t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    t.TableProperties.TableLook = new TableLook { FirstColumn = true };
                });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                string message = exception.Message.ToLowerInvariant();
                Assert.Contains("conditional row formatting", message);
                Assert.Contains("unsupported conditional row type", message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedConditionalTableStyleRowPropertiesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnsupportedConditionalTableStyleRowProperty";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unsupported Conditional Table Style Row Property" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new TableStyleProperties(
                    new TableStyleConditionalFormattingTableRowProperties(
                        new GridAfter { Val = 1 })) {
                    Type = TableStyleOverrideValues.FirstRow
                });
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                table.Edit(t => {
                    t.TableProperties!.TableStyle = new TableStyle { Val = styleId };
                    t.TableProperties.TableLook = new TableLook { FirstRow = true };
                });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("conditional row formatting", exception.Message.ToLowerInvariant());
                Assert.Contains("gridAfter", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableStyleParagraphFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocTableParagraphFormatting";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Table Paragraph Formatting" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleParagraphProperties(
                        new Justification { Val = JustificationValues.Center },
                        new SpacingBetweenLines { After = "120" },
                        new Indentation { Left = "360" }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].AddParagraph("Inherited", removeExistingParagraphs: true);
                    WordParagraph directOverride = table.Rows[0].Cells[1].AddParagraph("Direct", removeExistingParagraphs: true);
                    directOverride.Alignment = WordParagraphAlignment.Right;
                    directOverride.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                WordParagraph inheritedParagraph = row.Cells[0].Paragraphs[0];
                Assert.Equal("Inherited", inheritedParagraph.Text);
                Assert.Equal(WordParagraphAlignment.Center, inheritedParagraph.Alignment);
                Assert.Equal(120, checked((int?)(inheritedParagraph.LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, checked((int?)(inheritedParagraph.IndentationBefore?.ToTwips())));

                WordParagraph directParagraph = row.Cells[1].Paragraphs[0];
                Assert.Equal("Direct", directParagraph.Text);
                Assert.Equal(WordParagraphAlignment.Right, directParagraph.Alignment);
                Assert.Equal(240, checked((int?)(directParagraph.LineSpacingAfter?.ToTwips())));
                Assert.Equal(360, checked((int?)(directParagraph.IndentationBefore?.ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableStyleRunFormattingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocTableRunFormatting";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Table Run Formatting" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleRunProperties(
                        new Bold(),
                        new Color { Val = "FF0000" },
                        new FontSize { Val = "28" }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].AddParagraph("Inherited", removeExistingParagraphs: true);
                    WordParagraph directOverride = table.Rows[0].Cells[1].AddParagraph("Direct", removeExistingParagraphs: true);
                    directOverride.EditRun(r => {
                        r.RunProperties ??= new RunProperties();
                        r.RunProperties.Bold = new Bold { Val = false };
                        r.RunProperties.Italic = new Italic();
                        r.RunProperties.Color = new Color { Val = "0000FF" };
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                WordParagraph inheritedRun = row.Cells[0].Paragraphs[0];
                Assert.Equal("Inherited", inheritedRun.Text);
                Assert.True(inheritedRun.Bold);
                Assert.False(inheritedRun.Italic);
                Assert.Equal(OfficeColor.Parse("FF0000"), inheritedRun.Color);
                Assert.Equal(14, inheritedRun.FontSize?.ToPoints());

                WordParagraph directRun = row.Cells[1].Paragraphs[0];
                Assert.Equal("Direct", directRun.Text);
                Assert.False(directRun.Bold);
                Assert.True(directRun.Italic);
                Assert.Equal(OfficeColor.Parse("0000FF"), directRun.Color);
                Assert.Equal(14, directRun.FontSize?.ToPoints());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnacceptedVisualTableStyleApproximationBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                table.Style = WordTableStyle.GridTable1Light;
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));
                Assert.Contains(failure.Report.Diagnostics, finding => finding.Code == "word-doc-color-approximated");
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_IgnoresUnpaintedGapShadingWithZeroCellSpacing() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnpaintedGapShadingTable";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unpainted Gap Shading Table" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new StyleTableProperties(
                    new Shading { Val = ShadingPatternValues.Clear, Fill = "336699" }));
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                // Table-level shading paints cell gaps. With no cell spacing
                // it has no visible paint and must not trigger a color loss.
                document.Save(docPath);
                using WordDocument restored = WordDocument.Load(docPath);
                WordTableCell cell = Assert.Single(restored.Tables).Rows[0].Cells[0];
                Assert.Equal("Styled", cell.Paragraphs[0].Text);
                Assert.Null(cell.ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleBasedOnCustomShadingStyleAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseShadingTable";
            const string childStyleId = "NativeDocInheritedShadingTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                    baseStyle.Append(new StyleName { Val = "Native DOC Base Shading Table" });
                    baseStyle.Append(new BasedOn { Val = "TableNormal" });
                    baseStyle.Append(new StyleTableCellProperties(
                        new Shading {
                            Val = ShadingPatternValues.Clear,
                            Fill = "FF0000"
                        }));

                    var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                    childStyle.Append(new StyleName { Val = "Native DOC Inherited Shading Table" });
                    childStyle.Append(new BasedOn { Val = baseStyleId });

                    WordPartXml.EditStyles(document, styles => {
                        styles.Append(baseStyle);
                        styles.Append(childStyle);
                    });

                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableNormal);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = childStyleId });
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal("A1", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[0].ShadingFillColor);
                Assert.Equal("B1", reloadedTable.Rows[0].Cells[1].Paragraphs[0].Text);
                Assert.Equal(OfficeColor.Parse("FF0000"), reloadedTable.Rows[0].Cells[1].ShadingFillColor);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedInheritedCustomTableStyleCellSpacingBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string baseStyleId = "NativeDocBaseSpacingTable";
            const string childStyleId = "NativeDocInheritedUnsupportedSpacingTable";

            try {
                using WordDocument document = WordDocument.Create();
                var baseStyle = new Style { Type = StyleValues.Table, StyleId = baseStyleId, CustomStyle = true };
                baseStyle.Append(new StyleName { Val = "Native DOC Base Spacing Table" });
                baseStyle.Append(new BasedOn { Val = "TableNormal" });
                baseStyle.Append(new StyleTableProperties(
                    new TableCellSpacing { Width = "500", Type = TableWidthUnitValues.Pct }));

                var childStyle = new Style { Type = StyleValues.Table, StyleId = childStyleId, CustomStyle = true };
                childStyle.Append(new StyleName { Val = "Native DOC Inherited Unsupported Spacing Table" });
                childStyle.Append(new BasedOn { Val = baseStyleId });

                WordPartXml.EditStyles(document, styles => {
                    styles.Append(baseStyle);
                    styles.Append(childStyle);
                });

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
                table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = childStyleId });
                table.Rows[0].Cells[0].AddParagraph("Inherited spacing", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("table cell spacing", exception.Message.ToLowerInvariant());
                Assert.Contains("dxa", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedCustomTableStyleCellSpacingBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocUnsupportedSpacingTable";

            try {
                using WordDocument document = WordDocument.Create();
                var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                style.Append(new StyleName { Val = "Native DOC Unsupported Spacing Table" });
                style.Append(new BasedOn { Val = "TableNormal" });
                style.Append(new StyleTableProperties(
                    new TableCellSpacing { Width = "500", Type = TableWidthUnitValues.Pct }));
                WordPartXml.EditStyles(document, styles => styles.Append(style));

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("cell spacing", exception.Message.ToLowerInvariant());
                Assert.Contains("dxa", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocCustomTableStyleAutoPreferredWidthAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            const string styleId = "NativeDocAutoWidthTable";

            try {
                using (WordDocument document = WordDocument.Create()) {
                    var style = new Style { Type = StyleValues.Table, StyleId = styleId, CustomStyle = true };
                    style.Append(new StyleName { Val = "Native DOC Auto Width Table" });
                    style.Append(new BasedOn { Val = "TableNormal" });
                    style.Append(new StyleTableProperties(
                        new TableWidth { Width = "42", Type = TableWidthUnitValues.Auto }));
                    WordPartXml.EditStyles(document, styles => styles.Append(style));

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = styleId });
                    table.Rows[0].Cells[0].AddParagraph("Styled", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                Assert.Equal(WordTableWidthKind.Auto, reloadedTable.Width?.Kind);
                Assert.Equal(0, reloadedTable.Width?.ToNativeValue());
                Assert.Equal("Styled", reloadedTable.Rows[0].Cells[0].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocMultiParagraphTableCellsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("First", removeExistingParagraphs: true);
                    WordParagraph second = table.Rows[0].Cells[0].AddParagraph("Second");
                    second.Alignment = WordParagraphAlignment.Right;
                    table.Rows[0].Cells[1].AddParagraph("Single", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal(2, row.Cells.Count);
                Assert.Equal(2, row.Cells[0].Paragraphs.Count);
                Assert.Equal("First", row.Cells[0].Paragraphs[0].Text);
                Assert.Null(row.Cells[0].Paragraphs[0].Alignment);
                Assert.Equal("Second", row.Cells[0].Paragraphs[1].Text);
                Assert.Equal(WordParagraphAlignment.Right, row.Cells[0].Paragraphs[1].Alignment);
                Assert.Single(row.Cells[1].Paragraphs);
                Assert.Equal("Single", row.Cells[1].Paragraphs[0].Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNestedTablesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("Outer A", removeExistingParagraphs: true);
                    WordTable nestedTable = table.Rows[0].Cells[0].AddTable(1, 1, WordTableStyle.TableGrid);
                    nestedTable.Rows[0].Cells[0].AddParagraph("Inner A", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("Outer B", removeExistingParagraphs: true);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Equal(2, reloaded.TablesIncludingNestedTables.Count);
                WordTable outerTable = Assert.Single(reloaded.Tables);
                WordTableRow row = Assert.Single(outerTable.Rows);
                Assert.Equal(2, row.Cells.Count);
                Assert.Contains(row.Cells[0].Paragraphs, paragraph => paragraph.Text == "Outer A");
                WordTable reloadedNestedTable = Assert.Single(row.Cells[0].NestedTables);
                Assert.True(reloadedNestedTable.IsNestedTable);
                Assert.Equal("Inner A", Assert.Single(reloadedNestedTable.Rows[0].Cells[0].Paragraphs).Text);
                Assert.Contains(row.Cells[1].Paragraphs, paragraph => paragraph.Text == "Outer B");
                Assert.Empty(row.Cells[1].NestedTables);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksDeepNestedTablesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                WordTable nestedTable = table.Rows[0].Cells[0].AddTable(1, 1, WordTableStyle.TableGrid);
                WordTable deepNestedTable = nestedTable.Rows[0].Cells[0].AddTable(1, 1, WordTableStyle.TableGrid);
                deepNestedTable.Rows[0].Cells[0].AddParagraph("Deep", removeExistingParagraphs: true);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("depth 2", exception.Message, StringComparison.Ordinal);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocRowLevelTableBookmarksAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("First row", removeExistingParagraphs: true);
                    table.Rows[1].Cells[0].AddParagraph("Second row", removeExistingParagraphs: true);
                    table.Edit(t => {
                        TableRow[] rows = t.Elements<TableRow>().ToArray();
                        t.InsertAfter(new BookmarkStart { Id = "59", Name = "RowLevelBookmark" }, rows[0]);
                        t.InsertBefore(new BookmarkEnd { Id = "59" }, rows[1]);
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Contains(reloaded.Bookmarks, bookmark => bookmark.Name == "RowLevelBookmark");

                Table reloadedTable = Assert.Single(WordPartXml.Body(reloaded).Elements<Table>());
                TableRow[] reloadedRows = reloadedTable.Elements<TableRow>().ToArray();
                Assert.Equal(2, reloadedRows.Length);
                BookmarkEnd bookmarkEnd = Assert.IsType<BookmarkEnd>(reloadedRows[1].PreviousSibling());
                BookmarkStart bookmarkStart = Assert.IsType<BookmarkStart>(bookmarkEnd.PreviousSibling());
                Assert.Equal("RowLevelBookmark", bookmarkStart.Name?.Value);
                Assert.Equal(bookmarkStart.Id?.Value, bookmarkEnd.Id?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedRowLevelTableBookmarkRangesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
                table.Rows[0].Cells[0].AddParagraph("First row", removeExistingParagraphs: true);
                table.Rows[1].Cells[0].AddParagraph("Second row", removeExistingParagraphs: true);
                table.Edit(t => {
                    TableRow[] rows = t.Elements<TableRow>().ToArray();
                    t.InsertAfter(new BookmarkStart { Id = "61", Name = "RowLevelRangeBookmark" }, rows[0]);
                    t.InsertAfter(new BookmarkEnd { Id = "61" }, rows[1]);
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("zero-length", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksOrphanRowLevelTableBookmarkEndBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
                table.Rows[0].Cells[0].AddParagraph("First row", removeExistingParagraphs: true);
                table.Rows[1].Cells[0].AddParagraph("Second row", removeExistingParagraphs: true);
                table.Edit(t => {
                    TableRow[] rows = t.Elements<TableRow>().ToArray();
                    t.InsertAfter(new BookmarkEnd { Id = "62" }, rows[0]);
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("row-level table bookmarks", exception.Message);
                Assert.Contains("bookmarkEnd", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocRunLanguageAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph formatted = document.AddParagraph("Jezyk");
                    formatted.Language("pl-PL");

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "Jezyk".Length, 0x486D, 0x15, 0x04);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, 0, "Jezyk".Length, 0x486E, 0x15, 0x04);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph run = Assert.Single(reloaded.Paragraphs);
                Assert.Equal("Jezyk", run.Text);
                Assert.Equal("pl-PL", run.Language);
                Languages languages = Assert.IsType<Languages>(run.RunXml()?.RunProperties?.Languages);
                Assert.Equal("pl-PL", languages.Val?.Value);
                Assert.Equal("pl-PL", languages.EastAsia?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBodyAndTableParagraphMarkRunPropertiesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph bodyParagraph = document.AddParagraph("Body paragraph mark");
                    bodyParagraph.Edit(p => {
                        ParagraphProperties bodyProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        bodyProperties.Append(new ParagraphMarkRunProperties(new Bold()));
                    });

                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordParagraph cellParagraph = table.Rows[0].Cells[0].AddParagraph("Cell paragraph mark", removeExistingParagraphs: true);
                    cellParagraph.Edit(p => {
                        ParagraphProperties cellProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        cellProperties.Append(new ParagraphMarkRunProperties(new Bold()));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph reloadedBody = Assert.Single(reloaded.Paragraphs, paragraph => paragraph.Text == "Body paragraph mark");
                ParagraphMarkRunProperties bodyMarkRunProperties = Assert.IsType<ParagraphMarkRunProperties>(
                    reloadedBody.Xml().ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>());
                Assert.NotNull(bodyMarkRunProperties.GetFirstChild<Bold>());

                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordParagraph reloadedCell = Assert.Single(reloadedTable.Rows[0].Cells[0].Paragraphs);
                Assert.Equal("Cell paragraph mark", reloadedCell.Text);
                ParagraphMarkRunProperties cellMarkRunProperties = Assert.IsType<ParagraphMarkRunProperties>(
                    reloadedCell.Xml().ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>());
                Assert.NotNull(cellMarkRunProperties.GetFirstChild<Bold>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocHeaderParagraphMarkRunPropertiesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body");
                    WordParagraph headerParagraph = document.Sections[0].PageSetup.Header.AddParagraph();
                    headerParagraph.AddText("Rich header");
                    headerParagraph.Edit(p => {
                        ParagraphProperties paragraphProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        paragraphProperties.Append(new ParagraphMarkRunProperties(new Bold()));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordParagraph header = Assert.Single(Assert.Single(reloaded.Sections).PageSetup.Header.Paragraphs);
                Assert.Equal("Rich header", header.Text);
                ParagraphMarkRunProperties paragraphMarkRunProperties = Assert.IsType<ParagraphMarkRunProperties>(
                    header.Xml().ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>());
                Assert.NotNull(paragraphMarkRunProperties.GetFirstChild<Bold>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocNoteParagraphMarkRunPropertiesAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Body");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Rich footnote").Paragraph;
                    WordParagraph footnoteBody = footnoteReference.FootNote!.Paragraphs!.Single(noteParagraph => noteParagraph.Text == "Rich footnote");
                    footnoteBody.Edit(p => {
                        ParagraphProperties paragraphProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        paragraphProperties.Append(new ParagraphMarkRunProperties(new Bold()));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                WordFootNote footnote = Assert.Single(reloaded.FootNotes);
                WordParagraph reloadedFootnoteBody = footnote.Paragraphs!.Single(noteParagraph => noteParagraph.Text == " Rich footnote");
                ParagraphMarkRunProperties paragraphMarkRunProperties = Assert.IsType<ParagraphMarkRunProperties>(
                    reloadedFootnoteBody.Xml().ParagraphProperties?.GetFirstChild<ParagraphMarkRunProperties>());
                Assert.NotNull(paragraphMarkRunProperties.GetFirstChild<Bold>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Theory]
        [InlineData("header")]
        [InlineData("footer")]
        [InlineData("footnote")]
        [InlineData("endnote")]
        public void LegacyDoc_SaveDocPath_BlocksSectionPropertiesInNonBodyStoriesBeforeCreatingFile(string storyKind) {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Body");
                WordParagraph paragraph = storyKind switch {
                    "header" => document.Sections[0]
                        .PageSetup.Header
                        .AddParagraph("Header section break"),
                    "footer" => document.Sections[0]
                        .PageSetup.Footer
                        .AddParagraph("Footer section break"),
                    "footnote" => document.AddParagraph("Footnote reference")
                        .AddFootNote("Footnote section break").Paragraph
                        .FootNote!.Paragraphs!
                        .Single(noteParagraph => noteParagraph.Text == "Footnote section break"),
                    "endnote" => document.AddParagraph("Endnote reference")
                        .AddEndNote("Endnote section break").Paragraph
                        .EndNote!.Paragraphs!
                        .Single(noteParagraph => noteParagraph.Text == "Endnote section break"),
                    _ => throw new ArgumentOutOfRangeException(nameof(storyKind), storyKind, null)
                };

                paragraph.Edit(p => {
                    ParagraphProperties paragraphProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                    paragraphProperties.Append(new SectionProperties(
                        new PageSize {
                            Width = 15840U,
                            Height = 12240U,
                            Orient = PageOrientationValues.Landscape
                        }));
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("Unsupported paragraph property: sectPr", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksConflictingComplexScriptFontSizeBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph formatted = document.AddParagraph("Formatted");
                formatted.EditRun(r => {
                    r.RunProperties ??= new RunProperties();
                    r.RunProperties.FontSize = new FontSize { Val = "28" };
                    r.RunProperties.FontSizeComplexScript = new FontSizeComplexScript { Val = "30" };
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("font size", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksConflictingScriptFontFamiliesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph formatted = document.AddParagraph("Formatted");
                formatted.EditRun(r => {
                    r.RunProperties ??= new RunProperties();
                    r.RunProperties.RunFonts = new RunFonts {
                        Ascii = "Courier New",
                        ComplexScript = "Arial"
                    };
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("single font family", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksConflictingComplexScriptBoldBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph formatted = document.AddParagraph("Formatted");
                formatted.EditRun(r => {
                    r.RunProperties ??= new RunProperties();
                    r.RunProperties.Bold = new Bold();
                    r.RunProperties.BoldComplexScript = new BoldComplexScript {
                        Val = false
                    };
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("bold", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksAllCapsAndSmallCapsTogetherBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph formatted = document.AddParagraph("Formatted");
                formatted.EditRun(r => {
                    r.RunProperties ??= new RunProperties();
                    r.RunProperties.Caps = new Caps();
                    r.RunProperties.SmallCaps = new SmallCaps();
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("small-caps", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesRevisionTrackingSettings() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Tracked settings");
                document.Settings.TrackRevisions = true;

                document.Save(docPath);

                byte[] docBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(docBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(docBytes, "1Table");
                int dopOffset = BitConverter.ToInt32(wordDocumentStream, 0x192);
                uint dopFlags = BitConverter.ToUInt32(tableStream, dopOffset + 4);
                Assert.Equal(0x00008000U, dopFlags & 0x40008000U);
                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.Settings.TrackRevisions);
                Assert.Equal("Tracked settings", Assert.Single(reloaded.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesTrackedInsertionsAndDeletionsWithAuthorAndDate() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            DateTime insertedDate = new(2024, 5, 6, 7, 8, 0, DateTimeKind.Utc);
            DateTime deletedDate = new(2024, 5, 7, 9, 10, 0, DateTimeKind.Utc);

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Review ");
                paragraph.AddInsertedText("inserted", "Alice", insertedDate);
                paragraph.AddDeletedText("deleted", "Bob", deletedDate);

                document.Save(docPath);

                byte[] docBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(docBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(docBytes, "1Table");
                int authorTableOffset = BitConverter.ToInt32(wordDocumentStream, 0x232);
                int authorTableLength = BitConverter.ToInt32(wordDocumentStream, 0x236);
                Assert.True(authorTableOffset > 0);
                Assert.True(authorTableLength > 6);
                Assert.Equal(0xFFFF, BitConverter.ToUInt16(tableStream, authorTableOffset));
                Assert.Equal(3, BitConverter.ToUInt16(tableStream, authorTableOffset + 2));
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, "Review ".Length, "inserted".Length, 0x0801, 1);
                AssertChpxContainsSprmForCharacterRange(wordDocumentStream, tableStream, "Review inserted".Length, "deleted".Length, 0x0800, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Body body = WordPartXml.Body(reloaded);
                InsertedRun inserted = Assert.Single(body.Descendants<InsertedRun>());
                DeletedRun deleted = Assert.Single(body.Descendants<DeletedRun>());
                Assert.Equal("Alice", inserted.Author?.Value);
                Assert.Equal(insertedDate.Date.AddHours(7).AddMinutes(8), inserted.Date?.Value);
                Assert.Equal("inserted", inserted.InnerText);
                Assert.Equal("Bob", deleted.Author?.Value);
                Assert.Equal(deletedDate.Date.AddHours(9).AddMinutes(10), deleted.Date?.Value);
                Assert.Equal("deleted", deleted.InnerText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_CharacterFormattingReader_DecodesMicrosoftRevisionSprms() {
            IReadOnlyList<string> authors = new[] { "Unknown", "Alice", "Bob" };
            byte[] insertedGrpprl = { 0x01, 0x08, 0x01, 0x04, 0x48, 0x01, 0x00, 0x05, 0x68, 0xC8, 0x31, 0xC5, 0x27 };
            byte[] deletedGrpprl = { 0x00, 0x08, 0x01, 0x63, 0x48, 0x02, 0x00, 0x64, 0x68, 0xC8, 0x39, 0xC5, 0x47 };

            LegacyDocCharacterFormat inserted = LegacyDocCharacterFormattingReader.ReadGrpprl(
                insertedGrpprl,
                0,
                insertedGrpprl.Length,
                Array.Empty<string>(),
                authors);
            LegacyDocCharacterFormat deleted = LegacyDocCharacterFormattingReader.ReadGrpprl(
                deletedGrpprl,
                0,
                deletedGrpprl.Length,
                Array.Empty<string>(),
                authors);

            Assert.Equal(LegacyDocRevisionKind.Inserted, inserted.Revision.Kind);
            Assert.Equal("Alice", inserted.Revision.Author);
            Assert.Equal(new DateTime(2024, 5, 6, 7, 8, 0), inserted.Revision.Date);
            Assert.Equal(LegacyDocRevisionKind.Deleted, deleted.Revision.Kind);
            Assert.Equal("Bob", deleted.Revision.Author);
            Assert.Equal(new DateTime(2024, 5, 7, 7, 8, 0), deleted.Revision.Date);
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesTrackedRevisionMarkupInNonBodyStories() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            DateTime revisionDate = new(2024, 6, 7, 8, 9, 0, DateTimeKind.Utc);

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Body");
                WordSection section = document.Sections[0];
                section.PageSetup.Header.AddParagraph("Header ").AddInsertedText("inserted", "Alice", revisionDate);
                section.PageSetup.Footer.AddParagraph("Footer ").AddDeletedText("deleted", "Bob", revisionDate);

                WordParagraph paragraph = document.AddParagraph("Notes");
                paragraph.AddFootNote("Footnote").Paragraph.FootNote!.Paragraphs![1].AddInsertedText(" inserted", "Alice", revisionDate);
                paragraph.AddEndNote("Endnote").Paragraph.EndNote!.Paragraphs![1].AddDeletedText(" deleted", "Bob", revisionDate);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                InsertedRun headerInsertion = Assert.Single(WordPartXml.Headers(reloaded).SelectMany(part => part.Descendants<InsertedRun>()));
                DeletedRun footerDeletion = Assert.Single(WordPartXml.Footers(reloaded).SelectMany(part => part.Descendants<DeletedRun>()));
                InsertedRun footnoteInsertion = Assert.Single(WordPartXml.Footnotes(reloaded)!.Descendants<InsertedRun>());
                DeletedRun endnoteDeletion = Assert.Single(WordPartXml.Endnotes(reloaded)!.Descendants<DeletedRun>());
                Assert.Equal("Alice", headerInsertion.Author?.Value);
                Assert.Equal("inserted", headerInsertion.InnerText);
                Assert.Equal("Bob", footerDeletion.Author?.Value);
                Assert.Equal("deleted", footerDeletion.InnerText);
                Assert.Equal("Alice", footnoteInsertion.Author?.Value);
                Assert.Equal(" inserted", footnoteInsertion.InnerText);
                Assert.Equal("Bob", endnoteDeletion.Author?.Value);
                Assert.Equal(" deleted", endnoteDeletion.InnerText);
                Assert.All(
                    new DateTime?[] { headerInsertion.Date?.Value, footerDeletion.Date?.Value, footnoteInsertion.Date?.Value, endnoteDeletion.Date?.Value },
                    date => Assert.Equal(new DateTime(2024, 6, 7, 8, 9, 0), date));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesTrackedRevisionMarkupInCommentsAndTables() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            DateTime revisionDate = new(2024, 7, 8, 9, 10, 0, DateTimeKind.Utc);

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph anchor = document.AddParagraph("Commented");
                anchor.AddComment("OfficeIMO", "OI", "Comment ");
                WordComment comment = Assert.Single(document.Comments);
                comment.Paragraphs[0].AddInsertedText("inserted", "Alice", revisionDate);
                comment.Paragraphs[0].AddDeletedText("deleted", "Bob", revisionDate);

                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                WordParagraph cellParagraph = table.Rows[0].Cells[0].Paragraphs[0];
                cellParagraph.AddText("Cell ");
                cellParagraph.AddInsertedText("inserted", "Alice", revisionDate);
                cellParagraph.AddDeletedText("deleted", "Bob", revisionDate);

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.Contains(
                    WordPartXml.Body(reloaded).Descendants<InsertedRun>(),
                    revision => revision.InnerText == "inserted" && revision.Author?.Value == "Alice");
                Assert.Contains(
                    WordPartXml.Body(reloaded).Descendants<DeletedRun>(),
                    revision => revision.InnerText == "deleted" && revision.Author?.Value == "Bob");
                WordComment reloadedComment = Assert.Single(reloaded.Comments);
                InsertedRun commentInsertion = Assert.Single(reloadedComment.Paragraphs[0].Xml().Descendants<InsertedRun>());
                DeletedRun commentDeletion = Assert.Single(reloadedComment.Paragraphs[0].Xml().Descendants<DeletedRun>());
                Assert.Equal("inserted", commentInsertion.InnerText);
                Assert.Equal("deleted", commentDeletion.InnerText);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksTrackedMoveMarkupBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Review ");
                paragraph.Edit(p => {
                    p.Append(new MoveFromRun(
                        new Run(new DeletedText("moved") { Space = SpaceProcessingModeValues.Preserve })) {
                        Author = "OfficeIMO",
                        Date = new DateTime(2024, 8, 9, 10, 11, 0, DateTimeKind.Utc),
                        Id = WordHeadersAndFooters.GenerateRevisionId()
                    });
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("tracked move", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesTrackedInlinePictureRevision() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string jpegPath = Path.Combine(_directoryWithImages, "Kulek.jpg");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Picture ");
                paragraph.AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(18));
                paragraph.Edit(p => {
                    Run sourceRun = p.Elements<Run>().Last(run => run.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
                    DocumentFormat.OpenXml.Wordprocessing.Drawing drawing = sourceRun.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.Drawing>()!;
                    drawing.Remove();
                    var pictureRun = new Run(drawing);
                    if (!sourceRun.ChildElements.Any(element => element is not RunProperties)) {
                        sourceRun.Remove();
                    }

                    p.Append(new InsertedRun(pictureRun) {
                        Author = "Alice",
                        Date = new DateTime(2024, 9, 10, 11, 12, 0, DateTimeKind.Utc),
                        Id = WordHeadersAndFooters.GenerateRevisionId()
                    });
                });

                document.Save(docPath);

                using WordDocument reloaded = WordDocument.Load(docPath);
                InsertedRun insertedPicture = Assert.Single(
                    WordPartXml.Body(reloaded).Descendants<InsertedRun>());
                Assert.Equal("Alice", insertedPicture.Author?.Value);
                Assert.Single(insertedPicture.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
                Assert.Single(reloaded.Images);
                Assert.Equal("Picture ", string.Concat(reloaded.Paragraphs.Select(item => item.Text)));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesBodyComments() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Commented");
                paragraph.AddComment("OfficeIMO", "OI", "Native DOC comment");

                document.Save(docPath);

                byte[] docBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(docBytes, "WordDocument");
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0x5C) > 0);
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0xBE) > 0);
                Assert.True(BitConverter.ToInt32(wordDocumentStream, 0xC6) > 0);

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.Contains(reloaded.Paragraphs, item => item.Text == "Commented");
                WordComment comment = Assert.Single(reloaded.Comments);
                Assert.Equal("Native DOC comment", comment.Text);
                Assert.Equal("OI", comment.Initials);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_NativeSave_RoundTripsImportedFormattedCommentStory() {
            byte[] source = LegacyDocTestBuilder.CreateSimpleDocWithFormattedCommentStory(
                "Body with formatted comment");
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string docxPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");

            try {
                using (WordDocument document = WordDocument.Load(new MemoryStream(source))) {
                    Assert.Equal("plain bold italic", Assert.Single(document.Comments).Text);
                    document.Save(docPath);
                }

                using (WordDocument reloaded = WordDocument.Load(docPath)) {
                    WordComment comment = Assert.Single(reloaded.Comments);
                    Assert.Equal("plain bold italic", comment.Text);
                    Assert.Equal("LD", comment.Initials);
                    reloaded.Save(docxPath);
                }

                AssertFormattedCommentRuns(docxPath);
            } finally {
                DeleteIfExists(docPath);
                DeleteIfExists(docxPath);
            }
        }

        [Fact]
        public void LegacyDoc_NativeSave_WritesMultipleCommentsAlongsideOtherStories() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.Sections[0]
                        .PageSetup.Header
                        .AddParagraph("Review header");
                    WordParagraph first = document.AddParagraph("First review paragraph");
                    first.AddComment("OfficeIMO", "A1", "First comment");
                    first.AddFootNote("Review footnote");
                    first.AddEndNote("Review endnote");
                    WordParagraph second = document.AddParagraph("Second review paragraph");
                    second.AddComment("OfficeIMO", "B2", "Second comment");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.Equal(
                    new[] { "First comment", "Second comment" },
                    reloaded.Comments.Select(comment => comment.Text).ToArray());
                Assert.Equal(new[] { "A1", "B2" }, reloaded.Comments.Select(comment => comment.Initials).ToArray());
                Assert.Equal(" Review footnote", Assert.Single(reloaded.FootNotes).Paragraphs![1].Text);
                Assert.Equal(" Review endnote", Assert.Single(reloaded.EndNotes).Paragraphs![1].Text);
                Assert.Contains(
                    reloaded.Sections[0].PageSetup.Header.Paragraphs,
                    paragraph => paragraph.Text == "Review header");
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksThreadedCommentRepliesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Commented");
                paragraph.AddComment("OfficeIMO", "OI", "Parent comment");
                WordComment comment = Assert.Single(document.Comments);
                comment.AddReply("Reviewer", "RV", "Reply comment");

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("threaded replies", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksResolvedCommentMetadataBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                WordParagraph paragraph = document.AddParagraph("Commented");
                paragraph.AddComment("OfficeIMO", "OI", "Resolved comment");
                Assert.Single(document.Comments).MarkResolved();

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("resolved-state", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksCommentMarkersInNonBodyStoriesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Body");
                WordSection section = document.Sections[0];
                AddCommentMarkers(section.PageSetup.Header.AddParagraph("Header "), "101");
                AddCommentMarkers(section.PageSetup.Footer.AddParagraph("Footer "), "102");

                WordParagraph paragraph = document.AddParagraph("Notes");
                AddCommentMarkers(paragraph.AddFootNote("Footnote").Paragraph.FootNote!.Paragraphs![1], "103");
                AddCommentMarkers(paragraph.AddEndNote("Endnote").Paragraph.EndNote!.Paragraphs![1], "104");

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("comments", exception.Message.ToLowerInvariant());
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesAndReloadsBodyAndTableInlinePictures() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string roundTripPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string jpegPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string pngPath = Path.Combine(_directoryWithImages, "BackgroundImage.png");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph jpegParagraph = document.AddParagraph("Before JPEG ");
                    jpegParagraph.AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(40));
                    jpegParagraph.AddText(" after JPEG");
                    document.AddParagraph("PNG").AddImage(pngPath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(24));
                    WordParagraph tableParagraph = document.AddTable(1, 1, WordTableStyle.TableGrid)
                        .Rows[0]
                        .Cells[0]
                        .AddParagraph("Cell ", removeExistingParagraphs: true);
                    tableParagraph.AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(18));
                    tableParagraph.AddText(" after picture");
                    document.AddParagraph("Picture control ")
                        .AddPictureControl(jpegPath, OfficeLength.Pixels(22), OfficeLength.Pixels(17), alias: "Legacy picture", tag: "legacy-picture");

                    document.Save(docPath);
                }

                byte[] docBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(docBytes, "WordDocument");
                byte[] dataStream = ReadCompoundStream(docBytes, "Data");
                Assert.NotEmpty(dataStream);
                Assert.NotEqual(0, BitConverter.ToUInt16(wordDocumentStream, 0x0A) & 0x0008);

                using (WordDocument reloaded = WordDocument.Load(docPath)) {
                    Assert.Equal(4, reloaded.Images.Count);
                    Assert.Equal("image/jpeg", reloaded.Images[0].ContentType);
                    Assert.Equal(File.ReadAllBytes(jpegPath), reloaded.Images[0].ToBytes());
                    Assert.InRange((reloaded.Images[0].Width?.ToPixels())!.Value, 49.99, 50.01);
                    Assert.InRange((reloaded.Images[0].Height?.ToPixels())!.Value, 39.99, 40.01);
                    Assert.Equal("image/png", reloaded.Images[1].ContentType);
                    Assert.Equal(File.ReadAllBytes(pngPath), reloaded.Images[1].ToBytes());
                    Assert.InRange((reloaded.Images[1].Width?.ToPixels())!.Value, 31.99, 32.01);
                    Assert.InRange((reloaded.Images[1].Height?.ToPixels())!.Value, 23.99, 24.01);
                    Assert.Equal("image/jpeg", reloaded.Images[2].ContentType);
                    Assert.Equal(File.ReadAllBytes(jpegPath), reloaded.Images[2].ToBytes());
                    Assert.InRange((reloaded.Images[2].Width?.ToPixels())!.Value, 21.99, 22.01);
                    Assert.InRange((reloaded.Images[2].Height?.ToPixels())!.Value, 16.99, 17.01);
                    Assert.Equal("image/jpeg", reloaded.Images[3].ContentType);
                    Assert.Equal(File.ReadAllBytes(jpegPath), reloaded.Images[3].ToBytes());
                    Assert.InRange((reloaded.Images[3].Width?.ToPixels())!.Value, 19.99, 20.01);
                    Assert.InRange((reloaded.Images[3].Height?.ToPixels())!.Value, 17.99, 18.01);
                    Assert.Contains(
                        "Before JPEG  after JPEG",
                        string.Concat(reloaded.Paragraphs.Select(paragraph => paragraph.Text)),
                        StringComparison.Ordinal);
                    WordTable table = Assert.Single(reloaded.Tables);
                    Assert.Equal(
                        "Cell  after picture",
                        string.Concat(table.Rows[0].Cells[0].Paragraphs.Select(paragraph => paragraph.Text)));
                    Assert.Empty(reloaded.LegacyDocPreservedFeatures);
                    Assert.Empty(reloaded.LegacyDocCompoundFeatures);

                    reloaded.Save(roundTripPath);
                }

                byte[] roundTripData = ReadCompoundStream(File.ReadAllBytes(roundTripPath), "Data");
                Assert.Equal(dataStream, roundTripData);

                using WordDocument roundTripped = WordDocument.Load(roundTripPath);
                Assert.Equal(4, roundTripped.Images.Count);
            } finally {
                DeleteIfExists(docPath);
                DeleteIfExists(roundTripPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksFloatingBodyPicturesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Floating picture")
                    .AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.Square });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("inline pictures", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesAndReloadsHeaderFooterInlinePictures() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string roundTripPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string jpegPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string pngPath = Path.Combine(_directoryWithImages, "BackgroundImage.png");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body");
                    document.Sections[0].PageSetup.Header.AddParagraph("Header ").AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(40));
                    document.Sections[0].PageSetup.Footer.AddParagraph("Footer ").AddImage(pngPath, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(24));

                    document.Save(docPath);
                }

                using (LegacyDocLoadResult loadResult = WordDocument.LoadLegacyDocWithReport(docPath)) {
                    loadResult.EnsureNoImportErrors();
                    WordDocument reloaded = loadResult.Document;
                    Assert.Contains("doc-pictures-projected", loadResult.ImportReport.DiagnosticsByCode.Keys);
                    WordHeaderFooter header = reloaded.Sections[0].PageSetup.Header;
                    WordHeaderFooter footer = reloaded.Sections[0].PageSetup.Footer;
                    WordImage headerImage = Assert.Single(header.Images);
                    WordImage footerImage = Assert.Single(footer.Images);
                    Assert.Equal("image/jpeg", headerImage.ContentType);
                    Assert.Equal(File.ReadAllBytes(jpegPath), headerImage.ToBytes());
                    Assert.InRange((headerImage.Width?.ToPixels())!.Value, 49.99, 50.01);
                    Assert.InRange((headerImage.Height?.ToPixels())!.Value, 39.99, 40.01);
                    Assert.Equal("image/png", footerImage.ContentType);
                    Assert.Equal(File.ReadAllBytes(pngPath), footerImage.ToBytes());
                    Assert.InRange((footerImage.Width?.ToPixels())!.Value, 31.99, 32.01);
                    Assert.InRange((footerImage.Height?.ToPixels())!.Value, 23.99, 24.01);
                    Assert.Empty(reloaded.LegacyDocPreservedFeatures);
                    Assert.Empty(reloaded.LegacyDocCompoundFeatures);

                    reloaded.Save(roundTripPath);
                }

                using WordDocument roundTripped = WordDocument.Load(roundTripPath);
                Assert.Single(roundTripped.Sections[0].PageSetup.Header.Images);
                Assert.Single(roundTripped.Sections[0].PageSetup.Footer.Images);
            } finally {
                DeleteIfExists(docPath);
                DeleteIfExists(roundTripPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesAndReloadsNoteAndCommentInlinePictures() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string roundTripPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            string jpegPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
            string pngPath = Path.Combine(_directoryWithImages, "BackgroundImage.png");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph paragraph = document.AddParagraph("Pictures in stories");
                    WordParagraph footnoteReference = paragraph.AddFootNote("Footnote ").Paragraph;
                    footnoteReference.FootNote!.Paragraphs![1].AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(18));
                    WordParagraph endnoteReference = paragraph.AddEndNote("Endnote ").Paragraph;
                    endnoteReference.EndNote!.Paragraphs![1].AddImage(pngPath, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(16));
                    paragraph.AddComment("OfficeIMO", "OI", "Comment ");
                    Assert.Single(document.Comments).Paragraphs[0].AddImage(jpegPath, OfficeIMO.OfficeLength.Pixels(18), OfficeIMO.OfficeLength.Pixels(14));

                    document.Save(docPath);
                }

                using (LegacyDocLoadResult loadResult = WordDocument.LoadLegacyDocWithReport(docPath)) {
                    loadResult.EnsureNoImportErrors();
                    WordDocument reloaded = loadResult.Document;
                    Assert.Contains("doc-pictures-projected", loadResult.ImportReport.DiagnosticsByCode.Keys);

                    WordImage footnoteImage = Assert.Single(
                        Assert.Single(reloaded.FootNotes).Paragraphs!,
                        paragraph => paragraph.IsImage).Image!;
                    WordImage endnoteImage = Assert.Single(
                        Assert.Single(reloaded.EndNotes).Paragraphs!,
                        paragraph => paragraph.IsImage).Image!;
                    WordImage commentImage = Assert.Single(
                        Assert.Single(reloaded.Comments).Paragraphs,
                        paragraph => paragraph.IsImage).Image!;
                    Assert.Equal(File.ReadAllBytes(jpegPath), footnoteImage.ToBytes());
                    Assert.InRange((footnoteImage.Width?.ToPixels())!.Value, 19.99, 20.01);
                    Assert.InRange((footnoteImage.Height?.ToPixels())!.Value, 17.99, 18.01);
                    Assert.Equal(File.ReadAllBytes(pngPath), endnoteImage.ToBytes());
                    Assert.InRange((endnoteImage.Width?.ToPixels())!.Value, 23.99, 24.01);
                    Assert.InRange((endnoteImage.Height?.ToPixels())!.Value, 15.99, 16.01);
                    Assert.Equal(File.ReadAllBytes(jpegPath), commentImage.ToBytes());
                    Assert.InRange((commentImage.Width?.ToPixels())!.Value, 17.99, 18.01);
                    Assert.InRange((commentImage.Height?.ToPixels())!.Value, 13.99, 14.01);
                    Assert.Empty(reloaded.LegacyDocPreservedFeatures);
                    Assert.Empty(reloaded.LegacyDocCompoundFeatures);

                    reloaded.Save(roundTripPath);
                }

                using WordDocument roundTripped = WordDocument.Load(roundTripPath);
                Assert.Single(Assert.Single(roundTripped.FootNotes).Paragraphs!, paragraph => paragraph.IsImage);
                Assert.Single(Assert.Single(roundTripped.EndNotes).Paragraphs!, paragraph => paragraph.IsImage);
                Assert.Single(Assert.Single(roundTripped.Comments).Paragraphs, paragraph => paragraph.IsImage);
            } finally {
                DeleteIfExists(docPath);
                DeleteIfExists(roundTripPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksChartPartsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Chart placeholder");
                WordPackageXml.AddPart(document, WordPackageXml.Main(document).PartName,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
                    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", "/word/charts/chart1.xml",
                    Encoding.UTF8.GetBytes(new Charts.ChartSpace(new Charts.Chart()).OuterXml));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("Charts", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksEmbeddedPackagePartsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Embedded package placeholder");
                WordPackageXml.AddPart(document, WordPackageXml.Main(document).PartName,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                    "application/octet-stream", "/word/embeddings/package.bin", new byte[] { 1, 2, 3, 4 });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("Embedded objects and packages", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionPageSetupAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Landscape section");
                    document.PageSetup.Size.PageSize = WordPageSize.Letter;
                    document.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    document.Sections[0].PageSetup.Margins.Type = WordMargin.Narrow;
                    document.PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(((DocumentFormat.OpenXml.UInt32Value)540U) / 20D);
                    document.PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(((DocumentFormat.OpenXml.UInt32Value)900U) / 20D);
                    document.PageSetup.Margins.Gutter = global::OfficeIMO.OfficeLength.Points(((DocumentFormat.OpenXml.UInt32Value)360U) / 20D);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Landscape section", Assert.Single(reloaded.Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
                Assert.Equal((uint)540, checked((uint)(reloaded.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())));
                Assert.Equal((uint)900, checked((uint)(reloaded.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())));
                Assert.Equal((uint)360, checked((uint)(reloaded.PageSetup.Margins.Gutter.GetValueOrDefault().ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocMultipleSectionsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Portrait section");
                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.PageSetup.Size.PageSize = WordPageSize.Letter;
                    secondSection.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    secondSection.PageSetup.Margins.Type = WordMargin.Narrow;
                    secondSection.AddParagraph("Landscape section");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Portrait section", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Landscape section", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.Sections[1].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTextParagraphSectionBreakAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordParagraph firstSectionParagraph = document.AddParagraph("Text paragraph section");
                    firstSectionParagraph.Edit(p => {
                        ParagraphProperties paragraphProperties = p.GetFirstChild<ParagraphProperties>() ?? p.PrependChild(new ParagraphProperties());
                        paragraphProperties.Append(new SectionProperties(
                            new PageSize {
                                Width = 15840U,
                                Height = 12240U,
                                Orient = PageOrientationValues.Landscape
                            },
                            new PageMargin {
                                Top = 720,
                                Right = 720U,
                                Bottom = 720,
                                Left = 720U
                            }));
                    });
                    document.AddParagraph("Default section");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Text paragraph section", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Default section", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBodyContentControlSectionBreakAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    Paragraph defaultParagraph = document.AddParagraph("Default section").Xml();
                    var controlledParagraph = new Paragraph(
                        new ParagraphProperties(
                            new SectionProperties(
                                new PageSize {
                                    Width = 15840U,
                                    Height = 12240U,
                                    Orient = PageOrientationValues.Landscape
                                })),
                        new Run(new Text("Controlled section")));
                    var contentControl = new SdtBlock(
                        new SdtProperties(new SdtAlias { Val = "Legacy DOC body content control" }),
                        new SdtContentBlock(controlledParagraph));

                    WordPartXml.EditBody(document, body => body.InsertBefore(contentControl,
                        body.Elements<Paragraph>().Single(item => item.InnerText == defaultParagraph.InnerText)));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Controlled section", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Default section", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Empty(WordPartXml.Body(reloaded).Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocBodyContentControlTableSectionBreakAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    Paragraph defaultParagraph = document.AddParagraph("Default section").Xml();
                    var controlledTable = new Table(
                        new TableRow(
                            new TableCell(new Paragraph(new Run(new Text("Controlled A1")))),
                            new TableCell(new Paragraph(new Run(new Text("Controlled B1"))))));
                    var controlledSectionParagraph = new Paragraph(
                        new ParagraphProperties(
                            new SectionProperties(
                                new PageSize {
                                    Width = 15840U,
                                    Height = 12240U,
                                    Orient = PageOrientationValues.Landscape
                                },
                                new PageMargin {
                                    Top = 720,
                                    Right = 720U,
                                    Bottom = 720,
                                    Left = 720U
                                })),
                        new Run(new Text("Controlled section end")));
                    var contentControl = new SdtBlock(
                        new SdtProperties(new SdtAlias { Val = "Legacy DOC body content control table section" }),
                        new SdtContentBlock(controlledTable, controlledSectionParagraph));

                    WordPartXml.EditBody(document, body => body.InsertBefore(contentControl,
                        body.Elements<Paragraph>().Single(item => item.InnerText == defaultParagraph.InnerText)));

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                Assert.Equal(2, reloaded.Sections.Count);
                WordTable reloadedTable = Assert.Single(reloaded.Sections[0].Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("Controlled A1", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("Controlled B1", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal("Controlled section end", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal("Default section", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.Sections[0].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.Sections[0].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.Sections[0].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[0].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[0].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[0].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[0].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
                Assert.Empty(WordPartXml.Body(reloaded).Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionBreakAfterTableAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);

                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.PageSetup.Size.PageSize = WordPageSize.Letter;
                    secondSection.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    secondSection.PageSetup.Margins.Type = WordMargin.Narrow;
                    secondSection.AddParagraph("Landscape after table");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                WordTable reloadedTable = Assert.Single(reloaded.Sections[0].Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("A1", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("B1", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal("Landscape after table", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.Sections[1].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocTableCellContentControlAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Body with table cell content control");
                    WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                    WordTableCell cell = table.Rows[0].Cells[0];
                    cell.Edit(c => {
                        c.RemoveAllChildren<Paragraph>();
                        c.Append(new SdtBlock(
                            new SdtProperties(new SdtAlias { Val = "Legacy DOC table cell content control" }),
                            new SdtContentBlock(
                                new Paragraph(new Run(new Text("Controlled cell paragraph one"))),
                                new Paragraph(new Run(new Text("Controlled cell paragraph two"))))));
                    });

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Empty(reloaded.LegacyDocUnsupportedFeatures);
                WordTable reloadedTable = Assert.Single(reloaded.Tables);
                WordTableCell reloadedCell = reloadedTable.Rows[0].Cells[0];
                Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "Controlled cell paragraph one");
                Assert.Contains(reloadedCell.Paragraphs, paragraph => paragraph.Text == "Controlled cell paragraph two");
                Assert.Empty(reloadedCell.Xml().Descendants<SdtBlock>());
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksSectionPropertiesInsideTableCellContentControlBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Body with unsupported table cell section");
                WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
                WordTableCell cell = table.Rows[0].Cells[0];
                cell.Edit(c => {
                    c.RemoveAllChildren<Paragraph>();
                    c.Append(new SdtBlock(
                        new SdtProperties(new SdtAlias { Val = "Legacy DOC unsupported table cell section" }),
                        new SdtContentBlock(
                            new Paragraph(
                                new ParagraphProperties(
                                    new SectionProperties(
                                        new PageSize {
                                            Width = 15840U,
                                            Height = 12240U,
                                            Orient = PageOrientationValues.Landscape
                                        })),
                                new Run(new Text("Unsupported cell section"))))));
                });

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("Table cell content controls cannot contain section properties", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionBreakAfterMultiParagraphTableAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    WordTable table = document.AddTable(1, 2, WordTableStyle.TableGrid);
                    table.Rows[0].Cells[0].AddParagraph("A1 first", removeExistingParagraphs: true);
                    WordParagraph secondCellParagraph = table.Rows[0].Cells[0].AddParagraph("A1 second");
                    secondCellParagraph.Alignment = WordParagraphAlignment.Right;
                    table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);

                    WordSection secondSection = document.AddSection(WordSectionBreakType.NextPage);
                    secondSection.PageSetup.Size.PageSize = WordPageSize.Letter;
                    secondSection.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    secondSection.PageSetup.Margins.Type = WordMargin.Narrow;
                    secondSection.AddParagraph("Landscape after rich table");

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                WordTable reloadedTable = Assert.Single(reloaded.Sections[0].Tables);
                WordTableRow row = Assert.Single(reloadedTable.Rows);
                Assert.Equal("A1 first", row.Cells[0].Paragraphs[0].Text);
                Assert.Equal("A1 second", row.Cells[0].Paragraphs[1].Text);
                Assert.Equal(WordParagraphAlignment.Right, row.Cells[0].Paragraphs[1].Alignment);
                Assert.Equal("B1", row.Cells[1].Paragraphs[0].Text);
                Assert.Equal("Landscape after rich table", Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(OfficePageOrientation.Landscape, reloaded.Sections[1].PageSetup.Orientation);
                Assert.Equal((uint)15840, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Width?.ToTwips())));
                Assert.Equal((uint)12240, checked((uint?)(reloaded.Sections[1].PageSetup.Size.Height?.ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Top?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
                Assert.Equal(720, checked((int?)(reloaded.Sections[1].PageSetup.Margins.Bottom?.ToTwips())));
                Assert.Equal((uint)720, checked((uint)(reloaded.Sections[1].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Theory]
        [InlineData("continuous", "Continuous section")]
        [InlineData("nextColumn", "Next-column section")]
        [InlineData("nextPage", "Next-page section")]
        [InlineData("evenPage", "Even-page section")]
        [InlineData("oddPage", "Odd-page section")]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionBreakTypeAndReloadsThroughLegacyReader(string sectionBreakTypeKey, string sectionText) {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");
            SectionMarkValues sectionBreakType = GetSectionMarkValue(sectionBreakTypeKey);

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Before continuous section");
                    WordSection secondSection = document.AddSection(WordEnum<WordSectionBreakType>(sectionBreakType));
                    secondSection.AddParagraph(sectionText);

                    document.Save(docPath);
                }

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal(2, reloaded.Sections.Count);
                Assert.Equal("Before continuous section", Assert.Single(reloaded.Sections[0].Paragraphs).Text);
                Assert.Equal(sectionText, Assert.Single(reloaded.Sections[1].Paragraphs).Text);
                Assert.Equal(WordEnum<WordSectionBreakType>(sectionBreakType), reloaded.Sections[1].BreakType);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionColumnsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Columns");
                    document.Sections[0].ColumnCount = 2;
                    document.Sections[0].ColumnsSpace = global::OfficeIMO.OfficeLength.Points(36.03);
                    document.Sections[0].HasColumnSeparator = true;

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x500B, 1);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x900C, 721);
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x3019, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Columns", Assert.Single(reloaded.Paragraphs).Text);
                Assert.Equal(2, reloaded.Sections[0].ColumnCount);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(36.05), reloaded.Sections[0].ColumnsSpace);
                Assert.True(reloaded.Sections[0].HasColumnSeparator);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionPageNumberingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Page numbers");
                    document.Sections[0].AddPageNumbering(3, WordNumberFormat.UpperRoman);

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x300E, 1);
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x3011, 1);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x501C, 3);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Page numbers", Assert.Single(reloaded.Paragraphs).Text);
                PageNumberType pageNumberType = Assert.IsType<PageNumberType>(WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<PageNumberType>());
                Assert.Equal(3, pageNumberType.Start?.Value);
                Assert.Equal(NumberFormatValues.UpperRoman, pageNumberType.Format?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionRtlGutterAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("RTL gutter");
                    document.Sections[0].RtlGutter = true;

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x322A, 1);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("RTL gutter", Assert.Single(reloaded.Paragraphs).Text);
                Assert.True(reloaded.Sections[0].RtlGutter);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionVerticalAlignmentAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Bottom aligned section");
                    WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.Append(new VerticalTextAlignmentOnPage { Val = VerticalJustificationValues.Bottom }));

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x301A, 3);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Bottom aligned section", Assert.Single(reloaded.Paragraphs).Text);
                VerticalTextAlignmentOnPage verticalAlignment = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<VerticalTextAlignmentOnPage>()!;
                Assert.NotNull(verticalAlignment);
                Assert.Equal(VerticalJustificationValues.Bottom, verticalAlignment.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionLineNumberingAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Line numbering");
                    WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.Append(new LineNumberType {
                        CountBy = 2,
                        Distance = "360",
                        Start = 10,
                        Restart = LineNumberRestartValues.Continuous
                    }));

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x3013, 2);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x5015, 2);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x9016, 360);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x501B, 9);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Line numbering", Assert.Single(reloaded.Paragraphs).Text);
                LineNumberType lineNumbering = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<LineNumberType>()!;
                Assert.NotNull(lineNumbering);
                Assert.Equal(2, (int?)lineNumbering.CountBy?.Value);
                Assert.Equal("360", lineNumbering.Distance?.Value);
                Assert.Equal(10, (int?)lineNumbering.Start?.Value);
                Assert.Equal(LineNumberRestartValues.Continuous, lineNumbering.Restart?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionNoteSettingsAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Note settings");
                    document.Sections[0].AddFootnoteProperties(
                        WordNumberFormat.UpperLetter,
                        WordFootnotePosition.BeneathText,
                        WordNoteNumberRestart.EachPage,
                        startNumber: 3);
                    document.Sections[0].AddEndnoteProperties(
                        numberingFormat: WordNumberFormat.LowerLetter,
                        position: null,
                        restartNumbering: WordNoteNumberRestart.EachSection,
                        startNumber: 9);

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x303B, 2);
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x303C, 2);
                AssertSectionSepxContainsSingleByteSprm(wordDocumentStream, tableStream, 0x303E, 1);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x503F, 3);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x5040, 3);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x5041, 9);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x5042, 4);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Note settings", Assert.Single(reloaded.Paragraphs).Text);
                Assert.Equal(FootnotePositionValues.BeneathText, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.FootnotePosition?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachPage, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(3, (int?)WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.UpperLetter, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<FootnoteProperties>()?.NumberingFormat?.Val?.Value);
                Assert.Equal(RestartNumberValues.EachSection, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingRestart?.Val?.Value);
                Assert.Equal(9, (int?)WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingStart?.Val?.Value);
                Assert.Equal(NumberFormatValues.LowerLetter, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.NumberingFormat?.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedSectionEndnoteRestartBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Unsupported endnote restart");
                document.Sections[0].AddEndnoteProperties(restartNumbering: WordNoteNumberRestart.EachPage);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("endnote numbering restart for each page", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksUnsupportedSectionPageNumberFormatBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Unsupported page number format");
                document.Sections[0].AddPageNumbering(1, WordNumberFormat.Bullet);

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("page number format", exception.Message);
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocSectionEndnotePlacementAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Section-end endnote placement");
                    document.Sections[0].AddEndnoteProperties(position: WordEndnotePosition.SectionEnd);

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                int fcDop = BitConverter.ToInt32(wordDocumentStream, 0x192);
                int lcbDop = BitConverter.ToInt32(wordDocumentStream, 0x196);
                Assert.True(fcDop > 0);
                Assert.Equal(500, lcbDop);
                Assert.Equal(0u, (BitConverter.ToUInt32(tableStream, fcDop + 52) >> 16) & 0x3);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Section-end endnote placement", Assert.Single(reloaded.Paragraphs).Text);
                Assert.Equal(EndnotePositionValues.SectionEnd, WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<EndnoteProperties>()?.EndnotePosition?.Val?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_WritesNativeDocExtendedSectionLineNumberIntervalAndReloadsThroughLegacyReader() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("Extended line numbering");
                    WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.Append(new LineNumberType {
                        CountBy = 101,
                        Distance = "720",
                        Start = 4,
                        Restart = LineNumberRestartValues.NewPage
                    }));

                    document.Save(docPath);
                }

                byte[] compoundBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(compoundBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(compoundBytes, "1Table");
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x5015, 101);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x9016, 720);
                AssertSectionSepxContainsUInt16Sprm(wordDocumentStream, tableStream, 0x501B, 3);

                using WordDocument reloaded = WordDocument.Load(docPath);

                Assert.True(reloaded.SourceFormat == WordFileFormat.Doc);
                Assert.Equal("Extended line numbering", Assert.Single(reloaded.Paragraphs).Text);
                LineNumberType lineNumbering = WordPartXml.SectionProperties(reloaded.Sections[0]).GetFirstChild<LineNumberType>()!;
                Assert.NotNull(lineNumbering);
                Assert.Equal(101, (int?)lineNumbering.CountBy?.Value);
                Assert.Equal("720", lineNumbering.Distance?.Value);
                Assert.Equal(4, (int?)lineNumbering.Start?.Value);
                Assert.Equal(LineNumberRestartValues.NewPage, lineNumbering.Restart?.Value);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksNativeDocSaveWhenImportedLegacyDocHasCompoundFeaturesBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Load(new MemoryStream(LegacyDocTestBuilder.CreateSimpleDocWithDataStream("Blocked")));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("loaded from a legacy binary DOC source", exception.Message);
                Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "doc-binary-data-stream-present");
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_RoundTripsImportedLockedRevisionTrackingSettings() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Load(new MemoryStream(
                    LegacyDocTestBuilder.CreateSimpleDocWithRevisionTrackingDop(0x40008000, "Tracked save roundtrip")));

                document.Save(docPath);

                byte[] docBytes = File.ReadAllBytes(docPath);
                byte[] wordDocumentStream = ReadCompoundStream(docBytes, "WordDocument");
                byte[] tableStream = ReadCompoundStream(docBytes, "1Table");
                int dopOffset = BitConverter.ToInt32(wordDocumentStream, 0x192);
                uint dopFlags = BitConverter.ToUInt32(tableStream, dopOffset + 4);
                Assert.Equal(0x40008000U, dopFlags & 0x40008000U);
                using WordDocument reloaded = WordDocument.Load(docPath);
                Assert.True(reloaded.Settings.TrackRevisions);
                Assert.Equal(WordDocumentProtectionType.TrackedChanges, reloaded.Settings.ProtectionType);
                Assert.Equal("Tracked save roundtrip", Assert.Single(reloaded.Paragraphs).Text);
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveDocPath_BlocksNativeDocSaveWhenImportedLegacyDocHasMergedTableCellsBeforeCreatingFile() {
            string docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".doc");

            try {
                using WordDocument document = WordDocument.Load(new MemoryStream(LegacyDocTestBuilder.CreateUnicodeDocWithInvalidMergedTableCellDefinition()));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(docPath));

                Assert.Contains("loaded from a legacy binary DOC source", exception.Message);
                Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "doc-merged-table-cells-present");
                Assert.False(File.Exists(docPath));
            } finally {
                DeleteIfExists(docPath);
            }
        }

        [Fact]
        public void LegacyDoc_SaveStream_BlocksNativeDocSaveWhenImportedLegacyDocHasCompoundFeaturesBeforeWritingStream() {
            using WordDocument document = WordDocument.Load(new MemoryStream(LegacyDocTestBuilder.CreateSimpleDocWithDataStream("Blocked")));
            using var output = new MemoryStream(new byte[] { 1, 2, 3, 4 }, writable: true);

            OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
                document.Save(output,new OfficeIMO.Word.WordSaveOptions{Format=WordFileFormat.Doc}));

            Assert.Contains("loaded from a legacy binary DOC source", exception.Message);
            Assert.Contains(exception.Report.Diagnostics, diagnostic => diagnostic.Code == "doc-binary-data-stream-present");
            Assert.Equal(new byte[] { 1, 2, 3, 4 }, output.ToArray());
        }

        [Fact]
        public void LegacyDoc_NativeSave_WithExplicitLossConsent_RetainsCompoundPayloadStreams() {
            byte[] vbaPayload = { 0x01, 0x00, 0x56, 0x42, 0x41 };
            byte[] packagePayload = { 0x10, 0x20, 0x30, 0x40 };
            byte[] activeXPayload = { 0x41, 0x58, 0x01 };
            byte[] dataPayload = { 0x44, 0x41, 0x54, 0x41 };
            byte[] source = LegacyDocTestBuilder.CreateSimpleDocWithCompoundPayloadStreams(
                vbaPayload,
                packagePayload,
                activeXPayload,
                dataPayload,
                "Original compound body");

            using WordDocument document = WordDocument.Load(new MemoryStream(source));
            Assert.Contains(document.LegacyDocCompoundFeatures,
                feature => feature.Kind == DocCompoundFeatureKind.VbaProject);
            Assert.Contains(document.LegacyDocCompoundFeatures,
                feature => feature.Kind == DocCompoundFeatureKind.OleObject);
            Assert.Contains(document.LegacyDocCompoundFeatures,
                feature => feature.Kind == DocCompoundFeatureKind.ActiveXControl);
            Assert.Contains(document.LegacyDocCompoundFeatures,
                feature => feature.Kind == DocCompoundFeatureKind.BinaryData);
            Assert.Single(document.Paragraphs).Text = "Edited compound body";

            using var output = new MemoryStream();
            document.Save(output,new OfficeIMO.Word.WordSaveOptions{                LossPolicy = OfficeLossPolicy.Report
,Format=WordFileFormat.Doc});
            byte[] savedBytes = output.ToArray();

            Assert.Equal(vbaPayload, ReadCompoundStream(savedBytes, "_VBA_PROJECT_CUR/VBA/dir"));
            Assert.Equal(packagePayload, ReadCompoundStream(savedBytes, "ObjectPool/OLEPackage/\u0001Ole10Native"));
            Assert.Equal(activeXPayload, ReadCompoundStream(savedBytes, "ActiveX/ControlData"));
            Assert.Equal(dataPayload, ReadCompoundStream(savedBytes, "Data"));
            using WordDocument reloaded = WordDocument.Load(new MemoryStream(savedBytes));
            Assert.Equal("Edited compound body", Assert.Single(reloaded.Paragraphs).Text);
        }

        [Fact]
        public void LegacyDoc_NativeSave_RequiresExplicitSignatureInvalidationForLegacySignatureStorage() {
            byte[] signaturePayload = { 0x53, 0x49, 0x47, 0x4e };
            byte[] source = LegacyDocTestBuilder.CreateSimpleDocWithDigitalSignatureStream(
                signaturePayload,
                "Signed legacy body");

            using WordDocument document = WordDocument.Load(new MemoryStream(source));
            Assert.Contains(document.LegacyDocUnsupportedFeatures,
                feature => feature.Kind == DocUnsupportedFeatureKind.DigitalSignature);
            Assert.Contains(document.LegacyDocCompoundFeatures,
                feature => feature.Kind == DocCompoundFeatureKind.DigitalSignature);
            using var blockedOutput = new MemoryStream(new byte[] { 9, 8, 7 }, writable: true);

            NotSupportedException exception = Assert.ThrowsAny<NotSupportedException>(() =>
                document.Save(blockedOutput,new OfficeIMO.Word.WordSaveOptions{                    LossPolicy = OfficeLossPolicy.Report
,Format=WordFileFormat.Doc}));

            Assert.Contains(nameof(WordSaveOptions.SignatureMutationPolicy), exception.Message);
            Assert.Equal(new byte[] { 9, 8, 7 }, blockedOutput.ToArray());

            using var allowedOutput = new MemoryStream();
            document.Save(allowedOutput,new OfficeIMO.Word.WordSaveOptions{                LossPolicy = OfficeLossPolicy.Report,                SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
,Format=WordFileFormat.Doc});
            Assert.Equal(signaturePayload, ReadCompoundStream(allowedOutput.ToArray(), "_signatures"));
        }

        private static partial class LegacyDocTestBuilder {
            internal static byte[] CreateSimpleDoc(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                const int textOffset = 0x800;
                byte[] wordDocumentStream = CreateWordDocumentStream(text, textOffset: textOffset);
                byte[] tableStream = CreateTableStream(text.Length, textOffset);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithTable() {
                const string text = "A1\aB1\a\aA2\aB2\a\a\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithFormattedTableCell() {
                const string text = "A1\aB1\a\aA2\aB2\a\a\r";
                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithFormattedTableCell(text, textOffset, chpxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithCharacterBinTable(text.Length, textOffset, chpxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithFormattedTableCellParagraph() {
                const string text = "A1\aB1\a\aA2\aB2\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithFormattedTableCellParagraph(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithExplicitTableMarkersAndTrailingEmptyCell() {
                const string text = "A1\a\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithMultiParagraphTableCell() {
                const string text = "A1 first\rA1 second\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithSectionBoundaryInsideTableCell() {
                const string text = "A1 first\rA1 second\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                int firstCellParagraphEnd = "A1 first\r".Length;

                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateTwoSectionDescriptorPlc(firstCellParagraphEnd, text.Length, 0, 0);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);
                WriteInt32(wordDocumentStream, 0xCA, fcPlcfSed);
                WriteInt32(wordDocumentStream, 0xCE, sectionDescriptorPlc.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellWidths() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(text, textOffset, papxFkpOffset, new[] { 1440, 2880 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableRowHeight(int rowHeightOperand) {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    tableCellFormattingFlags: null,
                    rowHeightOperand: rowHeightOperand);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableRowFlags(bool rowCantSplit, bool rowIsHeader) {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    tableCellFormattingFlags: null,
                    rowHeightOperand: null,
                    rowCantSplit: rowCantSplit,
                    rowIsHeader: rowIsHeader);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableAlignment() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    extraRowSprms: new[] { CreateParagraphSprm(0x548A, 0x01, 0x00) });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableIndentation() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    tableLeftIndentTwips: 720);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithInvalidMergedTableCellDefinition() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    new ushort[] { 0x0003, 0x0000 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithSimpleNestedTable() {
                const string text = "Outer A\rInner A\r\r\aOuter B\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithSimpleNestedTable(
                    text,
                    textOffset,
                    papxFkpOffset,
                    nestedDepth: 2);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithBookmarkBeforeSimpleNestedTable() {
                const string text = "Outer A\r\rInner A\r\r\aOuter B\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithBookmarkedSimpleNestedTable(
                    text,
                    textOffset,
                    papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);
                AppendBookmarkTables(
                    ref tableStream,
                    wordDocumentStream,
                    name: "NestedTableBookmark",
                    startCharacter: "Outer A\r".Length,
                    endCharacter: "Outer A\r".Length,
                    terminalCharacter: text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithDeepNestedTableDescriptors() {
                const string text = "Outer A\rInner A\r\r\aOuter B\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithSimpleNestedTable(
                    text,
                    textOffset,
                    papxFkpOffset,
                    nestedDepth: 3);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithVerticalMergedTableCells() {
                const string text = "A1\aB1\a\aA2\aB2\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithTwoExplicitTableRows(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    firstRowCellFormattingFlags: new ushort[] { 0x0020, 0x0000 },
                    secondRowCellFormattingFlags: new ushort[] { 0x0040, 0x0000 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithHorizontalMergedTableCells() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 2880 },
                    new ushort[] { 0x0001, 0x0002 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellVerticalAlignment() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    new ushort[] { 0x0080, 0x0100 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellTextLayoutFlags() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    new ushort[] { 0x5000, 0x2000 });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellTextDirections() {
                const string text = "Clock\aCounter\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    new ushort[] {
                        0x0004,
                        0x000C
                    });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTablePreferredWidthAndAutofit() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    extraRowSprms: new[] {
                        CreateTablePreferredWidthSprm(0x03, 4320),
                        CreateParagraphSprm(0x3615, 1)
                    });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellMargins() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    tableCellPaddingSprms: new[] {
                        CreateTableCellPaddingSprm(0xD634, 0, 1, 0x01, 120),
                        CreateTableCellPaddingSprm(0xD634, 0, 1, 0x04, 160),
                        CreateTableCellPaddingSprm(0xD632, 1, 2, 0x02, 240),
                        CreateTableCellPaddingSprm(0xD632, 1, 2, 0x08, 300)
                    });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellSpacing() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    extraRowSprms: new[] { CreateTableCellSpacingSprm(240) });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellShading() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    extraRowSprms: new[] { CreateTableCellShadingSprm(CreateShd80(backgroundIco: 6), CreateShd80(backgroundIco: 7)) });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithTableCellBorders() {
                const string text = "A1\aB1\a\a\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                    text,
                    textOffset,
                    papxFkpOffset,
                    new[] { 1440, 1440 },
                    tableCellBorderBytes: new[] {
                        CreateTableCellBorderBytes(
                            top: CreateBrc80(sizeEighthPoints: 4, borderType: 0x01, colorIndex: 6, spacePoints: 2)),
                        CreateTableCellBorderBytes(
                            right: CreateBrc80(sizeEighthPoints: 8, borderType: 0x03, colorIndex: 2, spacePoints: 0))
                    });
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithDocumentProperties(DateTime created, DateTime modified, params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);
                byte[] summaryInformation = CreateSummaryInformationPropertySet(created, modified);
                byte[] documentSummaryInformation = CreateDocumentSummaryInformationPropertySet();

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, "\u0005SummaryInformation", summaryInformation);
                    WriteStream(root, "\u0005DocumentSummaryInformation", documentSummaryInformation);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithUnreadableProperties(string paragraph, bool documentSummary, bool emptyStream) {
                string text = paragraph + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, documentSummary ? "\u0005DocumentSummaryInformation" : "\u0005SummaryInformation",
                        emptyStream ? Array.Empty<byte>() : new byte[] { 1, 2, 3, 4 });
                }
                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithBinaryCustomDocumentProperty(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);
                byte[] documentSummaryInformation = CreateDocumentSummaryInformationPropertySetWithBinaryCustomProperty();

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, "\u0005DocumentSummaryInformation", documentSummaryInformation);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithUnsupportedFeatureStorage(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    root.CreateStorage("_VBA_PROJECT_CUR");
                    root.CreateStorage("ObjectPool");
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithNestedCollidingStreams(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    var nestedStorage = root.CreateStorage("EmbeddedWordObject");
                    using (CfbStream nestedWordDocument = nestedStorage.CreateStream("WordDocument")) {
                        byte[] nestedBytes = { 0x00, 0x01, 0x02, 0x03 };
                        nestedWordDocument.Write(nestedBytes, 0, nestedBytes.Length);
                    }

                    using (CfbStream nestedTable = nestedStorage.CreateStream("1Table")) {
                        byte[] nestedBytes = { 0x04, 0x05, 0x06, 0x07 };
                        nestedTable.Write(nestedBytes, 0, nestedBytes.Length);
                    }
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithActiveXAndEmbeddedPackageStorage(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    root.CreateStorage("ActiveX");
                    var objectPool = root.CreateStorage("ObjectPool");
                    var packageStorage = objectPool.CreateStorage("OLEPackage");
                    using CfbStream nativePackage = packageStorage.CreateStream("\u0001Ole10Native");
                    nativePackage.Write(new byte[] { 1, 2, 3, 4 }, 0, 4);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithDataStream(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, "Data", new byte[] { 1, 2, 3, 4 });
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithCompoundPayloadStreams(
                byte[] vbaPayload,
                byte[] packagePayload,
                byte[] activeXPayload,
                byte[] dataPayload,
                params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, "Data", dataPayload);

                    var vbaProject = root.CreateStorage("_VBA_PROJECT_CUR");
                    var vba = vbaProject.CreateStorage("VBA");
                    using (CfbStream dir = vba.CreateStream("dir")) {
                        dir.Write(vbaPayload, 0, vbaPayload.Length);
                    }

                    var objectPool = root.CreateStorage("ObjectPool");
                    var packageStorage = objectPool.CreateStorage("OLEPackage");
                    using (CfbStream nativePackage = packageStorage.CreateStream("\u0001Ole10Native")) {
                        nativePackage.Write(packagePayload, 0, packagePayload.Length);
                    }

                    var activeX = root.CreateStorage("ActiveX");
                    using CfbStream controlData = activeX.CreateStream("ControlData");
                    controlData.Write(activeXPayload, 0, activeXPayload.Length);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithDigitalSignatureStream(
                byte[] signaturePayload,
                params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                    WriteStream(root, "_signatures", signaturePayload);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFibFlags(ushort fibFlags, params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text, fibFlags: fibFlags);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithRevisionTrackingDop(uint dopSecondFlags, params string[] paragraphs) {
                return CreateSimpleDocWithDop(0, dopSecondFlags, paragraphs);
            }

            internal static byte[] CreateSimpleDocWithFacingPagesDop(params string[] paragraphs) {
                return CreateSimpleDocWithDop(0x0001, 0, paragraphs);
            }

            internal static byte[] CreateSimpleDocWithEndnotePlacementDop(byte endnotePlacement, params string[] paragraphs) {
                return CreateSimpleDocWithDop(0, 0, paragraphs, endnotePlacement);
            }

            private static byte[] CreateSimpleDocWithDop(ushort dopFirstFlags, uint dopSecondFlags, params string[] paragraphs) {
                return CreateSimpleDocWithDop(dopFirstFlags, dopSecondFlags, paragraphs, endnotePlacement: null);
            }

            private static byte[] CreateSimpleDocWithDop(ushort dopFirstFlags, uint dopSecondFlags, string[] paragraphs, byte? endnotePlacement) {
                string text = string.Join("\r", paragraphs) + "\r";
                const int dopOffset = 21;
                int dopLength = endnotePlacement == null ? 8 : 56;
                byte[] wordDocumentStream = CreateWordDocumentStream(text, fcDop: dopOffset, lcbDop: dopLength);
                byte[] tableStream = CreateTableStream(text.Length);
                Array.Resize(ref tableStream, dopOffset + dopLength);
                WriteUInt16(tableStream, dopOffset, dopFirstFlags);
                WriteUInt32(tableStream, dopOffset + 4, dopSecondFlags);
                if (endnotePlacement != null) {
                    WriteUInt32(tableStream, dopOffset + 52, (uint)endnotePlacement.Value << 16);
                }

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFibVersion(ushort nFib, params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(text, nFib: nFib);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithUnsupportedStoryCounts(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpFtn: 3,
                    ccpHdd: 5,
                    ccpAtn: 7,
                    ccpEdn: 11,
                    ccpTxbx: 13,
                    ccpHdrTxbx: 17);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithUnsupportedStoryBookmark(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpFtn: 3,
                    ccpHdd: 5,
                    ccpAtn: 7,
                    ccpEdn: 11,
                    ccpTxbx: 13,
                    ccpHdrTxbx: 17);
                byte[] tableStream = CreateTableStream(text.Length);
                int bookmarkStartCharacter = text.Length + 1;
                int bookmarkEndCharacter = bookmarkStartCharacter + 4;
                AppendBookmarkTables(
                    ref tableStream,
                    wordDocumentStream,
                    "UnprojectedStoryBookmark",
                    bookmarkStartCharacter,
                    bookmarkEndCharacter,
                    bookmarkEndCharacter);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithReadableTextBoxStories(string bodyText, string bodyTextBoxText, string headerTextBoxText) {
                string bodyStory = bodyText + "\r";
                string bodyTextBoxStory = bodyTextBoxText + "\r";
                string headerTextBoxStory = headerTextBoxText + "\r";
                string text = bodyStory + bodyTextBoxStory + headerTextBoxStory;
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpTxbx: bodyTextBoxStory.Length,
                    ccpHdrTxbx: headerTextBoxStory.Length,
                    ccpTextOverride: bodyStory.Length);
                byte[] tableStream = CreateTableStream(text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithReadableTextBoxStoryBookmark(string bodyText, string bodyTextBoxText, string bookmarkName) {
                string bodyStory = bodyText + "\r";
                string bodyTextBoxStory = bodyTextBoxText + "\r";
                string text = bodyStory + bodyTextBoxStory;
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpTxbx: bodyTextBoxStory.Length,
                    ccpTextOverride: bodyStory.Length);
                byte[] tableStream = CreateTableStream(text.Length);
                int bookmarkStartCharacter = bodyStory.Length;
                int bookmarkEndCharacter = bookmarkStartCharacter + bodyTextBoxText.Length;
                AppendBookmarkTables(
                    ref tableStream,
                    wordDocumentStream,
                    bookmarkName,
                    bookmarkStartCharacter,
                    bookmarkEndCharacter,
                    text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFormattedTextBoxStory(string bodyText) {
                const string textBoxText = "plain bold italic";
                string bodyStory = bodyText + "\r";
                string bodyTextBoxStory = textBoxText + "\r";
                string text = bodyStory + bodyTextBoxStory;

                const int textOffset = 0x800;
                const int chpxFkpOffset = 0xA00;
                byte[] tableStream = CreateTableStream(text.Length, textOffset);
                int fcPlcfBteChpx = AppendCompressedCharacterBinTable(ref tableStream, textOffset, text.Length, chpxFkpOffset);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpTxbx: bodyTextBoxStory.Length,
                    ccpTextOverride: bodyStory.Length,
                    textOffset: textOffset,
                    fcPlcfBteChpx: fcPlcfBteChpx,
                    lcbPlcfBteChpx: 12,
                    minimumLength: chpxFkpOffset + 512);

                WriteFormattedNoteChpxFkp(wordDocumentStream, chpxFkpOffset, textOffset, bodyStory.Length, textBoxText.Length, text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFootnoteStory(string bodyText, string footnoteText, bool omitReferencePlc = false) {
                string documentText = bodyText + "\u0002\r";
                string footnoteStory = footnoteText + "\r";
                string text = documentText + footnoteStory;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcffndRef = tableStream.Length;
                byte[] footnoteReferencePlc = CreateFootnoteReferencePlc(bodyText.Length);
                Array.Resize(ref tableStream, tableStream.Length + footnoteReferencePlc.Length);
                Buffer.BlockCopy(footnoteReferencePlc, 0, tableStream, fcPlcffndRef, footnoteReferencePlc.Length);

                int fcPlcffndTxt = tableStream.Length;
                byte[] footnoteTextPlc = CreateFootnoteTextPlc(footnoteStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + footnoteTextPlc.Length);
                Buffer.BlockCopy(footnoteTextPlc, 0, tableStream, fcPlcffndTxt, footnoteTextPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpFtn: footnoteStory.Length,
                    fcPlcffndRef: fcPlcffndRef,
                    lcbPlcffndRef: omitReferencePlc ? 0 : footnoteReferencePlc.Length,
                    fcPlcffndTxt: fcPlcffndTxt,
                    lcbPlcffndTxt: footnoteTextPlc.Length,
                    ccpTextOverride: documentText.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithCommentStory(string bodyText, string commentText, bool omitReferencePlc = false) {
                string documentText = bodyText + "\u0005\r";
                string commentStory = commentText + "\r";
                string text = documentText + commentStory;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfandRef = tableStream.Length;
                byte[] commentReferencePlc = CreateCommentReferencePlc(bodyText.Length, "LD");
                Array.Resize(ref tableStream, tableStream.Length + commentReferencePlc.Length);
                Buffer.BlockCopy(commentReferencePlc, 0, tableStream, fcPlcfandRef, commentReferencePlc.Length);

                int fcPlcfandTxt = tableStream.Length;
                byte[] commentTextPlc = CreateCommentTextPlc(commentStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + commentTextPlc.Length);
                Buffer.BlockCopy(commentTextPlc, 0, tableStream, fcPlcfandTxt, commentTextPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpAtn: commentStory.Length,
                    fcPlcfandRef: fcPlcfandRef,
                    lcbPlcfandRef: omitReferencePlc ? 0 : commentReferencePlc.Length,
                    fcPlcfandTxt: fcPlcfandTxt,
                    lcbPlcfandTxt: commentTextPlc.Length,
                    ccpTextOverride: documentText.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithLeadingCommentStory(string bodyText, string commentText) {
                string documentText = "\u0005" + bodyText + "\r";
                string commentStory = commentText + "\r";
                string text = documentText + commentStory;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfandRef = tableStream.Length;
                byte[] commentReferencePlc = CreateCommentReferencePlc(0, "LD");
                Array.Resize(ref tableStream, tableStream.Length + commentReferencePlc.Length);
                Buffer.BlockCopy(commentReferencePlc, 0, tableStream, fcPlcfandRef, commentReferencePlc.Length);

                int fcPlcfandTxt = tableStream.Length;
                byte[] commentTextPlc = CreateCommentTextPlc(commentStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + commentTextPlc.Length);
                Buffer.BlockCopy(commentTextPlc, 0, tableStream, fcPlcfandTxt, commentTextPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpAtn: commentStory.Length,
                    fcPlcfandRef: fcPlcfandRef,
                    lcbPlcfandRef: commentReferencePlc.Length,
                    fcPlcfandTxt: fcPlcfandTxt,
                    lcbPlcfandTxt: commentTextPlc.Length,
                    ccpTextOverride: documentText.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFormattedCommentStory(string bodyText) {
                const string commentText = "plain bold italic";
                string documentText = bodyText + "\u0005\r";
                string commentStory = commentText + "\r";
                string text = documentText + commentStory;

                const int textOffset = 0x800;
                const int chpxFkpOffset = 0xA00;
                byte[] tableStream = CreateTableStream(text.Length, textOffset);
                int fcPlcfandRef = tableStream.Length;
                byte[] commentReferencePlc = CreateCommentReferencePlc(bodyText.Length, "LD");
                Array.Resize(ref tableStream, tableStream.Length + commentReferencePlc.Length);
                Buffer.BlockCopy(commentReferencePlc, 0, tableStream, fcPlcfandRef, commentReferencePlc.Length);

                int fcPlcfandTxt = tableStream.Length;
                byte[] commentTextPlc = CreateCommentTextPlc(commentStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + commentTextPlc.Length);
                Buffer.BlockCopy(commentTextPlc, 0, tableStream, fcPlcfandTxt, commentTextPlc.Length);

                int fcPlcfBteChpx = AppendCompressedCharacterBinTable(ref tableStream, textOffset, text.Length, chpxFkpOffset);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpAtn: commentStory.Length,
                    fcPlcfandRef: fcPlcfandRef,
                    lcbPlcfandRef: commentReferencePlc.Length,
                    fcPlcfandTxt: fcPlcfandTxt,
                    lcbPlcfandTxt: commentTextPlc.Length,
                    ccpTextOverride: documentText.Length,
                    textOffset: textOffset,
                    fcPlcfBteChpx: fcPlcfBteChpx,
                    lcbPlcfBteChpx: 12,
                    minimumLength: chpxFkpOffset + 512);

                WriteFormattedNoteChpxFkp(wordDocumentStream, chpxFkpOffset, textOffset, documentText.Length, commentText.Length, text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFormattedFootnoteStory(string bodyText) {
                const string footnoteText = "plain bold italic";
                string documentText = bodyText + "\u0002\r";
                string footnoteStory = footnoteText + "\r";
                string text = documentText + footnoteStory;

                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                byte[] tableStream = CreateTableStream(text.Length, textOffset);
                int fcPlcffndRef = tableStream.Length;
                byte[] footnoteReferencePlc = CreateFootnoteReferencePlc(bodyText.Length);
                Array.Resize(ref tableStream, tableStream.Length + footnoteReferencePlc.Length);
                Buffer.BlockCopy(footnoteReferencePlc, 0, tableStream, fcPlcffndRef, footnoteReferencePlc.Length);

                int fcPlcffndTxt = tableStream.Length;
                byte[] footnoteTextPlc = CreateFootnoteTextPlc(footnoteStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + footnoteTextPlc.Length);
                Buffer.BlockCopy(footnoteTextPlc, 0, tableStream, fcPlcffndTxt, footnoteTextPlc.Length);

                int fcPlcfBteChpx = AppendCompressedCharacterBinTable(ref tableStream, textOffset, text.Length, chpxFkpOffset);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpFtn: footnoteStory.Length,
                    fcPlcffndRef: fcPlcffndRef,
                    lcbPlcffndRef: footnoteReferencePlc.Length,
                    fcPlcffndTxt: fcPlcffndTxt,
                    lcbPlcffndTxt: footnoteTextPlc.Length,
                    ccpTextOverride: documentText.Length,
                    textOffset: textOffset,
                    fcPlcfBteChpx: fcPlcfBteChpx,
                    lcbPlcfBteChpx: 12,
                    minimumLength: chpxFkpOffset + 512);

                WriteFormattedNoteChpxFkp(wordDocumentStream, chpxFkpOffset, textOffset, documentText.Length, footnoteText.Length, text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithEndnoteStory(string bodyText, string endnoteText, bool omitReferencePlc = false) {
                string documentText = bodyText + "\u0002\r";
                string endnoteStory = endnoteText + "\r";
                string text = documentText + endnoteStory;

                const int textOffset = 0x800;
                byte[] tableStream = CreateTableStream(text.Length, textOffset);
                int fcPlcfendRef = tableStream.Length;
                byte[] endnoteReferencePlc = CreateFootnoteReferencePlc(bodyText.Length);
                Array.Resize(ref tableStream, tableStream.Length + endnoteReferencePlc.Length);
                Buffer.BlockCopy(endnoteReferencePlc, 0, tableStream, fcPlcfendRef, endnoteReferencePlc.Length);

                int fcPlcfendTxt = tableStream.Length;
                byte[] endnoteTextPlc = CreateFootnoteTextPlc(endnoteStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + endnoteTextPlc.Length);
                Buffer.BlockCopy(endnoteTextPlc, 0, tableStream, fcPlcfendTxt, endnoteTextPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpEdn: endnoteStory.Length,
                    fcPlcfendRef: fcPlcfendRef,
                    lcbPlcfendRef: omitReferencePlc ? 0 : endnoteReferencePlc.Length,
                    fcPlcfendTxt: fcPlcfendTxt,
                    lcbPlcfendTxt: endnoteTextPlc.Length,
                    textOffset: textOffset,
                    ccpTextOverride: documentText.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithFormattedEndnoteStory(string bodyText) {
                const string endnoteText = "plain bold italic";
                string documentText = bodyText + "\u0002\r";
                string endnoteStory = endnoteText + "\r";
                string text = documentText + endnoteStory;

                const int textOffset = 0x800;
                const int chpxFkpOffset = 0xA00;
                byte[] tableStream = CreateTableStream(text.Length, textOffset);
                int fcPlcfendRef = tableStream.Length;
                byte[] endnoteReferencePlc = CreateFootnoteReferencePlc(bodyText.Length);
                Array.Resize(ref tableStream, tableStream.Length + endnoteReferencePlc.Length);
                Buffer.BlockCopy(endnoteReferencePlc, 0, tableStream, fcPlcfendRef, endnoteReferencePlc.Length);

                int fcPlcfendTxt = tableStream.Length;
                byte[] endnoteTextPlc = CreateFootnoteTextPlc(endnoteStory.Length);
                Array.Resize(ref tableStream, tableStream.Length + endnoteTextPlc.Length);
                Buffer.BlockCopy(endnoteTextPlc, 0, tableStream, fcPlcfendTxt, endnoteTextPlc.Length);

                int fcPlcfBteChpx = AppendCompressedCharacterBinTable(ref tableStream, textOffset, text.Length, chpxFkpOffset);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    ccpEdn: endnoteStory.Length,
                    fcPlcfendRef: fcPlcfendRef,
                    lcbPlcfendRef: endnoteReferencePlc.Length,
                    fcPlcfendTxt: fcPlcfendTxt,
                    lcbPlcfendTxt: endnoteTextPlc.Length,
                    textOffset: textOffset,
                    ccpTextOverride: documentText.Length,
                    fcPlcfBteChpx: fcPlcfBteChpx,
                    lcbPlcfBteChpx: 12,
                    minimumLength: chpxFkpOffset + 512);

                WriteFormattedNoteChpxFkp(wordDocumentStream, chpxFkpOffset, textOffset, documentText.Length, endnoteText.Length, text.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithUnsupportedHeaderFooterStoryText(string bodyParagraph, string headerFooterStory) {
                string bodyText = bodyParagraph + "\r";
                string storyText = headerFooterStory + "\r";
                string documentText = bodyText + storyText;
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    documentText,
                    ccpTextOverride: bodyText.Length,
                    ccpHdd: storyText.Length);
                byte[] tableStream = CreateTableStream(documentText.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithHeaderFooterStories(string bodyParagraph, string defaultHeader, string defaultFooter) {
                string bodyText = bodyParagraph + "\r";
                string headerFooterText = CreateHeaderFooterStoryText(defaultHeader, defaultFooter, out byte[] headerFooterPlc);
                string documentText = bodyText + headerFooterText;
                byte[] tableStream = CreateTableStream(documentText.Length);
                int fcPlcfHdd = tableStream.Length;
                Array.Resize(ref tableStream, tableStream.Length + headerFooterPlc.Length);
                Buffer.BlockCopy(headerFooterPlc, 0, tableStream, fcPlcfHdd, headerFooterPlc.Length);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    documentText,
                    ccpTextOverride: bodyText.Length,
                    ccpHdd: headerFooterText.Length,
                    fcPlcfHdd: fcPlcfHdd,
                    lcbPlcfHdd: headerFooterPlc.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithMultipleSectionDescriptors(params string[] paragraphs) {
                string text = string.Join("\r", paragraphs) + "\r";
                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateTwoSectionDescriptorPlc(text.Length);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);
                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithTwoSectionPageSetup() {
                const string firstParagraph = "Portrait section";
                const string secondParagraph = "Landscape section";
                string text = firstParagraph + "\r" + secondParagraph + "\r";
                int firstSectionEnd = firstParagraph.Length + 1;
                const int firstSepxOffset = 0x300;
                const int secondSepxOffset = 0x340;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateTwoSectionDescriptorPlc(
                    firstSectionEnd,
                    text.Length,
                    firstSepxOffset,
                    secondSepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, firstSepxOffset, CreateSectionSepx());
                WriteBytesAt(
                    ref wordDocumentStream,
                    secondSepxOffset,
                    CreateSectionSepx(
                        orientation: 2,
                        pageWidth: 15840,
                        pageHeight: 12240,
                        marginLeft: 720,
                        marginRight: 720,
                        marginTop: 720,
                        marginBottom: 720));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithTitlePageSectionFlag() {
                const string paragraph = "First-page section";
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, sepxOffset, CreateSectionSepx(titlePage: true));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionColumns() {
                const string paragraph = "Column section";
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, sepxOffset, CreateSectionSepx(columnCount: 2, columnSpacing: 720, columnSeparator: true));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionPageNumbering() {
                return CreateSimpleDocWithSectionPageNumbering("Page-numbered section", 3, 1);
            }

            internal static byte[] CreateSimpleDocWithSectionOrdinalPageNumbering() {
                return CreateSimpleDocWithSectionPageNumbering("Ordinal page-numbered section", 5, 5);
            }

            internal static byte[] CreateSimpleDocWithSectionPageNumbering(string paragraph, int pageNumberStart, byte pageNumberFormat) {
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, sepxOffset, CreateSectionSepx(pageNumberStart: pageNumberStart, pageNumberFormat: pageNumberFormat, restartPageNumbering: true));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionRtlGutter() {
                const string paragraph = "RTL gutter section";
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, sepxOffset, CreateSectionSepx(rtlGutter: true));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionVerticalAlignment() {
                const string paragraph = "Vertically centered section";
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, sepxOffset, CreateSectionSepx(verticalAlignment: 1));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionLineNumbering() {
                const string paragraph = "Line-numbered section";
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(
                    ref wordDocumentStream,
                    sepxOffset,
                    CreateSectionSepx(
                        lineNumberRestart: 1,
                        lineNumberCountBy: 2,
                        lineNumberDistance: 360,
                        lineNumberStartMinusOne: 9));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionNoteSettings() {
                return CreateSimpleDocWithSectionNoteSettings("Note settings section", 3, 4);
            }

            internal static byte[] CreateSimpleDocWithSectionNoteSettings(string paragraph, int footnoteNumberFormat, int endnoteNumberFormat) {
                string text = paragraph + "\r";
                const int sepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateOneSectionDescriptorPlc(text.Length, sepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(
                    ref wordDocumentStream,
                    sepxOffset,
                    CreateSectionSepx(
                        footnotePosition: 2,
                        footnoteRestart: 2,
                        endnoteRestart: 1,
                        footnoteStart: 3,
                        footnoteNumberFormat: footnoteNumberFormat,
                        endnoteStart: 9,
                        endnoteNumberFormat: endnoteNumberFormat));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateSimpleDocWithSectionBreakKind(int sectionBreakOperand, string secondParagraph) {
                const string firstParagraph = "Before continuous section";
                string text = firstParagraph + "\r" + secondParagraph + "\r";
                int firstSectionEnd = firstParagraph.Length + 1;
                const int secondSepxOffset = 0x300;

                byte[] tableStream = CreateTableStream(text.Length);
                int fcPlcfSed = tableStream.Length;
                byte[] sectionDescriptorPlc = CreateTwoSectionDescriptorPlc(
                    firstSectionEnd,
                    text.Length,
                    0,
                    secondSepxOffset);
                Array.Resize(ref tableStream, tableStream.Length + sectionDescriptorPlc.Length);
                Buffer.BlockCopy(sectionDescriptorPlc, 0, tableStream, fcPlcfSed, sectionDescriptorPlc.Length);

                byte[] wordDocumentStream = CreateWordDocumentStream(
                    text,
                    fcPlcfSed: fcPlcfSed,
                    lcbPlcfSed: sectionDescriptorPlc.Length);
                WriteBytesAt(ref wordDocumentStream, secondSepxOffset, CreateSectionSepx(sectionBreakType: checked((byte)sectionBreakOperand)));

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithDirectCharacterFormatting() {
                const string text = "plain bold italic\r";
                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithDirectCharacterFormatting(text, textOffset, chpxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithCharacterBinTable(text.Length, textOffset, chpxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithExtendedDirectCharacterFormatting() {
                const string text = "plain under sized red strike double outline shadow emboss imprint hidden proof caps small super sub mark space direct\r";
                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithExtendedCharacterFormatting(text, textOffset, chpxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithCharacterBinTable(text.Length, textOffset, chpxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithFontFamilyFormatting() {
                const string text = "plain font\r";
                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                byte[] fontTable = CreateFontTable("Courier New");
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithFontFamilyFormatting(text, textOffset, chpxFkpOffset, fontTable.Length);
                byte[] tableStream = CreateUnicodeTableStreamWithCharacterBinTableAndFontTable(text.Length, textOffset, chpxFkpOffset / 512, fontTable);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphAlignment() {
                const string text = "left\rcenter\rright\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphAlignment(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphSpacingAndIndentation() {
                const string text = "plain\rformatted\rhanging\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphSpacingAndIndentation(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphPaginationFlags() {
                const string text = "plain\rpagination\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphPaginationFlags(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphShading() {
                const string text = "plain\rshaded\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphShading(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphBorders() {
                const string text = "plain\rbordered\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphBorders(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphTabStops() {
                const string text = "plain\rtabs\rclear\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphTabStops(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithSimpleNumberedParagraphs() {
                const string text = "plain\rnumbered one\rnumbered nested\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithSimpleNumberedParagraphs(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleLevelParagraphNumbering() {
                const string text = "style numbered\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Style Numbered",
                        CreateStyleParagraphFormatting(
                            CreateParagraphSprm(0x260A, 2),
                            CreateParagraphSprm(0x460B, 4, 0))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithBuiltInStyleLevelParagraphNumbering() {
                const string text = "built-in style numbered\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        1,
                        0,
                        "heading 1",
                        CreateStyleParagraphFormatting(
                            CreateParagraphSprm(0x260A, 1),
                            CreateParagraphSprm(0x460B, 5, 0))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphVerticalCharacterAlignment(byte alignment = 1) {
                const string text = "vertical alignment\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphVerticalCharacterAlignment(text, textOffset, papxFkpOffset, alignment);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphOutlineLevel() {
                const string text = "outline level\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphOutlineLevel(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphSuppressLineNumbers() {
                const string text = "suppress line numbers\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphSuppressLineNumbers(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphSuppressAutoHyphens() {
                const string text = "suppress auto hyphens\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphSuppressAutoHyphens(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphContextualSpacing() {
                const string text = "contextual spacing\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphContextualSpacing(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphMirrorIndents() {
                const string text = "mirror indents\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphMirrorIndents(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphTypographyProperty(string paragraphText, ushort sprm) {
                string text = paragraphText + "\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphTypographyProperty(text, textOffset, papxFkpOffset, sprm);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithParagraphBiDi() {
                const string text = "bidirectional paragraph\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithParagraphBiDi(text, textOffset, papxFkpOffset);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTable(text.Length, textOffset, papxFkpOffset / 512);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleLevelParagraphTabStops() {
                const string text = "style tabs\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Tab Style",
                        CreateStyleParagraphFormatting(CreateParagraphTabStopsSprm(
                            new[] { 3600 },
                            (1800, 1, 1)))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleLevelParagraphOutlineLevel() {
                const string text = "style outline level\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Outline Level",
                        CreateStyleParagraphFormatting(CreateParagraphSprm(0x2640, 3))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleLevelParagraphLayoutFlags() {
                const string text = "style layout flags\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Paragraph Layout Flags",
                        CreateStyleParagraphFormatting(
                            CreateParagraphSprm(0x242A, 1),
                            CreateParagraphSprm(0x246D, 1),
                            CreateParagraphSprm(0x2470, 1),
                            CreateParagraphSprm(0x2441, 1),
                            CreateParagraphSprm(0x2433, 1),
                            CreateParagraphSprm(0x2434, 1),
                            CreateParagraphSprm(0x2435, 1),
                            CreateParagraphSprm(0x2436, 1),
                            CreateParagraphSprm(0x2437, 1),
                            CreateParagraphSprm(0x2438, 1))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleLevelCapsDoubleStrikeAndVerticalPosition() {
                const string text = "caps style\rsmall style\rsuper style\rsub style\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Caps Double",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(
                            CreateCharacterSprm(0x083B, 1),
                            CreateCharacterSprm(0x2A53, 1),
                            CreateCharacterSprm(0x0838, 1),
                            CreateCharacterSprm(0x0839, 1),
                            CreateCharacterSprm(0x0858, 1),
                            CreateCharacterSprm(0x0854, 1),
                            CreateCharacterSprm(0x083C, 1),
                            CreateCharacterSprm(0x0875, 1))),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Small Caps",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(CreateCharacterSprm(0x083A, 1))),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Super",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(CreateCharacterSprm(0x2A48, 1))),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Sub",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(CreateCharacterSprm(0x2A48, 2))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleLevelCapsDoubleStrikeAndVerticalPosition(text, textOffset, papxFkpOffset, styleSheet.Length);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithCustomStyleLevelUnderlineAndCharacterSpacing() {
                const string text = "style underline spacing\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Underline Spacing",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(
                            CreateCharacterSprm(0x2A3E, 1),
                            CreateCharacterSprm(0x8840, 0x50, 0x00))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithStyleRunFormattingAndDirectExplicitOffRunFormatting(bool includeProhibitedStyleHighlight = false) {
                const string text = "direct off\r";
                const int textOffset = 0x200;
                const int chpxFkpOffset = 0x400;
                const int papxFkpOffset = 0x600;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Inherited Run Style",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(
                            CreateCharacterSprm(0x0835, 1),
                            CreateCharacterSprm(0x0836, 1),
                            CreateCharacterSprm(0x0837, 1),
                            CreateCharacterSprm(0x2A53, 1),
                            CreateCharacterSprm(0x0838, 1),
                            CreateCharacterSprm(0x0839, 1),
                            CreateCharacterSprm(0x0858, 1),
                            CreateCharacterSprm(0x0854, 1),
                            CreateCharacterSprm(0x083C, 1),
                            CreateCharacterSprm(0x0875, 1),
                            CreateCharacterSprm(0x083B, 1),
                            CreateCharacterSprm(0x2A3E, 1),
                            includeProhibitedStyleHighlight ? CreateCharacterSprm(0x2A0C, 7) : Array.Empty<byte>(),
                            CreateCharacterSprm(0x2A48, 1))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndexAndDirectCharacterFormatting(
                    text,
                    textOffset,
                    chpxFkpOffset,
                    papxFkpOffset,
                    styleSheet.Length,
                    1,
                    CreateChpx(
                        CreateCharacterSprm(0x0835, 0),
                        CreateCharacterSprm(0x0836, 0),
                        CreateCharacterSprm(0x0837, 0),
                        CreateCharacterSprm(0x2A53, 0),
                        CreateCharacterSprm(0x0838, 0),
                        CreateCharacterSprm(0x0839, 0),
                        CreateCharacterSprm(0x0858, 0),
                        CreateCharacterSprm(0x0854, 0),
                        CreateCharacterSprm(0x083C, 0),
                        CreateCharacterSprm(0x0875, 0),
                        CreateCharacterSprm(0x083B, 0),
                        CreateCharacterSprm(0x083A, 0),
                        CreateCharacterSprm(0x2A3E, 0),
                        CreateCharacterSprm(0x2A0C, 0),
                        CreateCharacterSprm(0x2A48, 0)));
                byte[] tableStream = CreateUnicodeTableStreamWithCharacterAndParagraphBinTablesAndStyleSheet(
                    text.Length,
                    textOffset,
                    chpxFkpOffset / 512,
                    papxFkpOffset / 512,
                    styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithCustomStyleLevelParagraphFrame() {
                const string text = "custom frame style\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        0,
                        "Paragraph Frame",
                        CreateStyleParagraphFormatting(
                            CreateParagraphSprm(0x442D, 0xC0, 0x00),
                            CreateParagraphSprm(0x6424, CreateBrc80(sizeEighthPoints: 4, borderType: 0x01, colorIndex: 6, spacePoints: 2)),
                            CreateParagraphSprm(0x6425, CreateBrc80(sizeEighthPoints: 8, borderType: 0x03, colorIndex: 2, spacePoints: 0)))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 1);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithBuiltInStyleLevelFormatting() {
                const string text = "built in heading\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        1,
                        0,
                        "heading 1",
                        CreateStyleParagraphFormatting(
                            CreateParagraphSprm(0x2461, 1),
                            CreateParagraphSprm(0xA413, 0xF0, 0x00),
                            CreateParagraphSprm(0xA414, 0x78, 0x00),
                            CreateParagraphSprm(0x442D, 0xC0, 0x00),
                            CreateParagraphSprm(0x6424, CreateBrc80(sizeEighthPoints: 4, borderType: 0x01, colorIndex: 6, spacePoints: 2)),
                            CreateParagraphTabStopsSprm(
                                Array.Empty<int>(),
                                (1440, 0, 0),
                                (4320, 2, 3))),
                        CreateStyleCharacterFormatting(
                            CreateCharacterSprm(0x0835, 1),
                            CreateCharacterSprm(0x0838, 1),
                            CreateCharacterSprm(0x0839, 1),
                            CreateCharacterSprm(0x0858, 1),
                            CreateCharacterSprm(0x0854, 1),
                            CreateCharacterSprm(0x083C, 1),
                            CreateCharacterSprm(0x0875, 1),
                            CreateCharacterSprm(0x2A3E, 1),
                            CreateCharacterSprm(0x6870, 0x33, 0x66, 0x99, 0x00),
                            CreateCharacterSprm(0x4A43, 0x20, 0x00))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithBuiltInStyleLevelFormatting(text, textOffset, papxFkpOffset, styleSheet.Length);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateUnicodeDocWithInheritedBuiltInStyleFormatting() {
                const string text = "inherited heading\r";
                const int textOffset = 0x200;
                const int papxFkpOffset = 0x400;
                byte[] styleSheet = CreateStyleSheet(
                    CreateParagraphStyleRecord(0, 0x0FFF, "Normal"),
                    CreateParagraphStyleRecord(
                        1,
                        0,
                        "heading 1",
                        CreateStyleParagraphFormatting(CreateParagraphSprm(0x2461, 1)),
                        CreateStyleCharacterFormatting(
                            CreateCharacterSprm(0x0835, 1),
                            CreateCharacterSprm(0x6870, 0x33, 0x66, 0x99, 0x00))),
                    CreateParagraphStyleRecord(
                        0x0FFF,
                        1,
                        "Inherited Heading",
                        Array.Empty<byte>(),
                        CreateStyleCharacterFormatting(CreateCharacterSprm(0x0836, 1))));
                byte[] wordDocumentStream = CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheet.Length, 2);
                byte[] tableStream = CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(text.Length, textOffset, papxFkpOffset / 512, styleSheet);

                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "WordDocument", wordDocumentStream);
                    WriteStream(root, "1Table", tableStream);
                }

                return package.ToArray();
            }

            internal static byte[] CreateCompoundWithoutWordDocumentStream() {
                using var package = new MemoryStream();
                using (RootStorage root = RootStorage.Create(package, Version.V3, StorageModeFlags.LeaveOpen)) {
                    WriteStream(root, "NotWordDocument", new byte[] { 1, 2, 3 });
                }

                return package.ToArray();
            }

            private static byte[] CreateWordDocumentStream(
                string text,
                int ccpFtn = 0,
                int ccpHdd = 0,
                int ccpAtn = 0,
                int ccpEdn = 0,
                int ccpTxbx = 0,
                int ccpHdrTxbx = 0,
                ushort nFib = 0x00D9,
                ushort fibFlags = 0x0200,
                int fcPlcfSed = 0,
                int lcbPlcfSed = 0,
                int fcPlcffndRef = 0,
                int lcbPlcffndRef = 0,
                int fcPlcffndTxt = 0,
                int lcbPlcffndTxt = 0,
                int fcPlcfandRef = 0,
                int lcbPlcfandRef = 0,
                int fcPlcfandTxt = 0,
                int lcbPlcfandTxt = 0,
                int fcPlcfendRef = 0,
                int lcbPlcfendRef = 0,
                int fcPlcfendTxt = 0,
                int lcbPlcfendTxt = 0,
                int fcPlcfHdd = 0,
                int lcbPlcfHdd = 0,
                int fcDop = 0,
                int lcbDop = 0,
                int fcPlcfBteChpx = 0,
                int lcbPlcfBteChpx = 0,
                int? ccpTextOverride = null,
                int textOffset = 0x200,
                int minimumLength = 0) {
                const int fibLength = 0x1AA;
                byte[] textBytes = EncodeWindows1252(text);
                var stream = new byte[Math.Max(minimumLength, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, nFib);
                WriteUInt16(stream, 0x0A, fibFlags);
                WriteInt32(stream, 0x4C, ccpTextOverride ?? text.Length);
                WriteInt32(stream, 0x50, ccpFtn);
                WriteInt32(stream, 0x54, ccpHdd);
                WriteInt32(stream, 0x5C, ccpAtn);
                WriteInt32(stream, 0x60, ccpEdn);
                WriteInt32(stream, 0x64, ccpTxbx);
                WriteInt32(stream, 0x68, ccpHdrTxbx);
                WriteInt32(stream, 0xAA, fcPlcffndRef);
                WriteInt32(stream, 0xAE, lcbPlcffndRef);
                WriteInt32(stream, 0xB2, fcPlcffndTxt);
                WriteInt32(stream, 0xB6, lcbPlcffndTxt);
                WriteInt32(stream, 0xBA, fcPlcfandRef);
                WriteInt32(stream, 0xBE, lcbPlcfandRef);
                WriteInt32(stream, 0xC2, fcPlcfandTxt);
                WriteInt32(stream, 0xC6, lcbPlcfandTxt);
                if (fcPlcfendRef != 0 || lcbPlcfendRef != 0 || fcPlcfendTxt != 0 || lcbPlcfendTxt != 0) {
                    if (textOffset < 0x21A) {
                        throw new InvalidOperationException("Synthetic DOC fixtures with endnote PLC offsets must place text after the extended FIB endnote fields.");
                    }

                    WriteInt32(stream, 0x20A, fcPlcfendRef);
                    WriteInt32(stream, 0x20E, lcbPlcfendRef);
                    WriteInt32(stream, 0x212, fcPlcfendTxt);
                    WriteInt32(stream, 0x216, lcbPlcfendTxt);
                }
                WriteInt32(stream, 0xCA, fcPlcfSed);
                WriteInt32(stream, 0xCE, lcbPlcfSed);
                WriteInt32(stream, 0xFA, fcPlcfBteChpx);
                WriteInt32(stream, 0xFE, lcbPlcfBteChpx);
                WriteInt32(stream, 0xF2, fcPlcfHdd);
                WriteInt32(stream, 0xF6, lcbPlcfHdd);
                WriteInt32(stream, 0x192, fcDop);
                WriteInt32(stream, 0x196, lcbDop);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);
                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateTwoSectionDescriptorPlc(int characterCount) {
                return CreateTwoSectionDescriptorPlc(Math.Max(0, characterCount - 1), characterCount, 0, 0);
            }

            private static byte[] CreateTwoSectionDescriptorPlc(int firstSectionEnd, int characterCount, int firstSepxOffset, int secondSepxOffset) {
                var plc = new byte[36];
                WriteInt32(plc, 0, 0);
                WriteInt32(plc, 4, firstSectionEnd);
                WriteInt32(plc, 8, characterCount);
                WriteInt32(plc, 14, firstSepxOffset);
                WriteInt32(plc, 26, secondSepxOffset);
                return plc;
            }

            private static byte[] CreateOneSectionDescriptorPlc(int characterCount, int sepxOffset) {
                var plc = new byte[20];
                WriteInt32(plc, 0, 0);
                WriteInt32(plc, 4, characterCount);
                WriteInt32(plc, 10, sepxOffset);
                return plc;
            }

            private static byte[] CreateFootnoteReferencePlc(int referenceCharacterPosition) {
                var plc = new byte[10];
                WriteInt32(plc, 0, referenceCharacterPosition);
                WriteInt32(plc, 4, referenceCharacterPosition + 1);
                return plc;
            }

            private static byte[] CreateFootnoteTextPlc(int footnoteStoryLength) {
                var plc = new byte[8];
                WriteInt32(plc, 0, 0);
                WriteInt32(plc, 4, footnoteStoryLength);
                return plc;
            }

            private static byte[] CreateCommentReferencePlc(int referenceCharacterPosition, string initials) {
                var plc = new byte[38];
                WriteInt32(plc, 0, referenceCharacterPosition);
                WriteInt32(plc, 4, referenceCharacterPosition + 1);
                int characterCount = Math.Min(9, initials.Length);
                WriteUInt16(plc, 8, checked((ushort)characterCount));
                for (int index = 0; index < characterCount; index++) {
                    WriteUInt16(plc, 10 + (index * 2), checked((ushort)initials[index]));
                }

                WriteUInt16(plc, 28, 0);
                WriteUInt16(plc, 30, 0);
                WriteUInt16(plc, 32, 0);
                WriteInt32(plc, 34, -1);
                return plc;
            }

            private static byte[] CreateCommentTextPlc(int commentStoryLength) {
                var plc = new byte[8];
                WriteInt32(plc, 0, 0);
                WriteInt32(plc, 4, commentStoryLength);
                return plc;
            }

            private static byte[] CreateSectionSepx(
                byte? sectionBreakType = null,
                byte? orientation = null,
                int? pageWidth = null,
                int? pageHeight = null,
                int? marginLeft = null,
                int? marginRight = null,
                int? marginTop = null,
                int? marginBottom = null,
                bool titlePage = false,
                int? columnCount = null,
                int? columnSpacing = null,
                bool columnSeparator = false,
                int? pageNumberStart = null,
                byte? pageNumberFormat = null,
                bool restartPageNumbering = false,
                bool rtlGutter = false,
                byte? verticalAlignment = null,
                byte? lineNumberRestart = null,
                int? lineNumberCountBy = null,
                int? lineNumberDistance = null,
                int? lineNumberStartMinusOne = null,
                byte? footnotePosition = null,
                byte? footnoteRestart = null,
                byte? endnoteRestart = null,
                int? footnoteStart = null,
                int? footnoteNumberFormat = null,
                int? endnoteStart = null,
                int? endnoteNumberFormat = null) {
                var grpprl = new List<byte>();
                if (sectionBreakType != null) {
                    AddSingleByteSprm(grpprl, 0x3009, sectionBreakType.Value);
                }

                if (titlePage) {
                    AddSingleByteSprm(grpprl, 0x300A, 1);
                }

                if (orientation != null) {
                    AddSingleByteSprm(grpprl, 0x301D, orientation.Value);
                }

                if (columnCount != null) {
                    AddUInt16SprmIfPresent(grpprl, 0x500B, columnCount.Value - 1);
                }

                AddUInt16SprmIfPresent(grpprl, 0x900C, columnSpacing);
                if (columnSeparator) {
                    AddSingleByteSprm(grpprl, 0x3019, 1);
                }

                if (pageNumberFormat != null) {
                    AddSingleByteSprm(grpprl, 0x300E, pageNumberFormat.Value);
                }

                if (restartPageNumbering) {
                    AddSingleByteSprm(grpprl, 0x3011, 1);
                }

                AddUInt16SprmIfPresent(grpprl, 0x501C, pageNumberStart);
                AddUInt16SprmIfPresent(grpprl, 0xB01F, pageWidth);
                AddUInt16SprmIfPresent(grpprl, 0xB020, pageHeight);
                AddUInt16SprmIfPresent(grpprl, 0xB021, marginLeft);
                AddUInt16SprmIfPresent(grpprl, 0xB022, marginRight);
                AddUInt16SprmIfPresent(grpprl, 0x9023, marginTop);
                AddUInt16SprmIfPresent(grpprl, 0x9024, marginBottom);
                if (rtlGutter) {
                    AddSingleByteSprm(grpprl, 0x322A, 1);
                }
                if (verticalAlignment != null) {
                    AddSingleByteSprm(grpprl, 0x301A, verticalAlignment.Value);
                }
                if (lineNumberRestart != null) {
                    AddSingleByteSprm(grpprl, 0x3013, lineNumberRestart.Value);
                }
                AddUInt16SprmIfPresent(grpprl, 0x5015, lineNumberCountBy);
                AddUInt16SprmIfPresent(grpprl, 0x9016, lineNumberDistance);
                AddUInt16SprmIfPresent(grpprl, 0x501B, lineNumberStartMinusOne);
                if (footnotePosition != null) {
                    AddSingleByteSprm(grpprl, 0x303B, footnotePosition.Value);
                }
                if (footnoteRestart != null) {
                    AddSingleByteSprm(grpprl, 0x303C, footnoteRestart.Value);
                }
                if (endnoteRestart != null) {
                    AddSingleByteSprm(grpprl, 0x303E, endnoteRestart.Value);
                }
                AddUInt16SprmIfPresent(grpprl, 0x503F, footnoteStart);
                AddUInt16SprmIfPresent(grpprl, 0x5040, footnoteNumberFormat);
                AddUInt16SprmIfPresent(grpprl, 0x5041, endnoteStart);
                AddUInt16SprmIfPresent(grpprl, 0x5042, endnoteNumberFormat);

                var sepx = new byte[2 + grpprl.Count];
                WriteUInt16(sepx, 0, (ushort)grpprl.Count);
                grpprl.CopyTo(sepx, 2);
                return sepx;
            }

            private static void AddSingleByteSprm(List<byte> grpprl, ushort sprm, byte operand) {
                grpprl.Add((byte)(sprm & 0xFF));
                grpprl.Add((byte)(sprm >> 8));
                grpprl.Add(operand);
            }

            private static void AddUInt16SprmIfPresent(List<byte> grpprl, ushort sprm, int? operand) {
                if (operand == null) {
                    return;
                }

                grpprl.Add((byte)(sprm & 0xFF));
                grpprl.Add((byte)(sprm >> 8));
                grpprl.Add((byte)(operand.Value & 0xFF));
                grpprl.Add((byte)(operand.Value >> 8));
            }

            private static void WriteBytesAt(ref byte[] bytes, int offset, byte[] value) {
                if (bytes.Length < offset + value.Length) {
                    Array.Resize(ref bytes, offset + value.Length);
                }

                Buffer.BlockCopy(value, 0, bytes, offset, value.Length);
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithFormattedTableCell(string text, int textOffset, int chpxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(chpxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xFA, 21);
                WriteInt32(stream, 0xFE, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int firstCellEnd = textOffset + ("A1".Length * 2);
                int end = textOffset + (text.Length * 2);
                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] { textOffset, firstCellEnd, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateSingleSprmChpx(0x0835, 1)
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithFormattedTableCellParagraph(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int secondCellStart = textOffset + ("A1\a".Length * 2);
                int end = textOffset + (text.Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, secondCellStart, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x2461, 1),
                            CreateParagraphSprm(0xA414, 0x78, 0x00),
                            CreateParagraphSprm(0x840F, 0x68, 0x01))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithExplicitTableMarkers(
                string text,
                int textOffset,
                int papxFkpOffset,
                IReadOnlyList<int>? tableCellWidthsTwips = null,
                IReadOnlyList<ushort>? tableCellFormattingFlags = null,
                int? rowHeightOperand = null,
                bool rowCantSplit = false,
                bool rowIsHeader = false,
                int tableLeftIndentTwips = 0,
                IReadOnlyList<byte[]>? tableCellPaddingSprms = null,
                IReadOnlyList<byte[]>? tableCellBorderBytes = null,
                IReadOnlyList<byte[]>? extraRowSprms = null,
                IReadOnlyList<byte[]>? extraCellSprms = null) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int[] markerEnds = GetFirstMarkerEnds(text, textOffset, 3);
                int firstCellMarkerEnd = markerEnds[0];
                int secondCellMarkerEnd = markerEnds[1];
                int rowMarkerEnd = markerEnds[2];
                int end = textOffset + (text.Length * 2);
                var cellSprms = new List<byte[]> {
                    CreateParagraphSprm(0x2416, 1)
                };
                if (extraCellSprms != null) {
                    cellSprms.AddRange(extraCellSprms);
                }

                byte[] tableCellPapx = CreateParagraphPropertiesPapx(cellSprms.ToArray());
                var rowSprms = new List<byte[]> {
                    CreateParagraphSprm(0x2416, 1),
                    CreateParagraphSprm(0x2417, 1)
                };
                if (tableCellWidthsTwips != null) {
                    rowSprms.Add(CreateTableDefinitionSprm(tableCellWidthsTwips, tableCellFormattingFlags, tableCellBorderBytes, tableLeftIndentTwips));
                }

                if (rowHeightOperand != null) {
                    rowSprms.Add(CreateTableRowHeightSprm(rowHeightOperand.Value));
                }

                if (rowCantSplit) {
                    rowSprms.Add(CreateParagraphSprm(0x3466, 1));
                }

                if (rowIsHeader) {
                    rowSprms.Add(CreateParagraphSprm(0x3404, 1));
                }

                if (tableCellPaddingSprms != null) {
                    rowSprms.AddRange(tableCellPaddingSprms);
                }

                if (extraRowSprms != null) {
                    rowSprms.AddRange(extraRowSprms);
                }

                byte[] tableRowPapx = CreateParagraphPropertiesPapx(rowSprms.ToArray());
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, firstCellMarkerEnd, secondCellMarkerEnd, rowMarkerEnd, end },
                    new Dictionary<int, byte[]> {
                        [0] = tableCellPapx,
                        [1] = tableCellPapx,
                        [2] = tableRowPapx
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithSimpleNestedTable(
                string text,
                int textOffset,
                int papxFkpOffset,
                int nestedDepth) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int[] paragraphEnds = GetFirstTableParagraphEnds(text, textOffset, 7);
                int end = textOffset + (text.Length * 2);
                byte[] outerCellPapx = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2416, 1));
                byte[] innerCellPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateInt32ParagraphSprm(0x6649, nestedDepth),
                    CreateParagraphSprm(0x244B, 1));
                byte[] innerTerminatingPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateInt32ParagraphSprm(0x6649, nestedDepth),
                    CreateParagraphSprm(0x244B, 1),
                    CreateParagraphSprm(0x244C, 1));
                byte[] outerRowPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateParagraphSprm(0x2417, 1),
                    CreateTableDefinitionSprm(new[] { 1440, 2880 }));
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] {
                        textOffset,
                        paragraphEnds[0],
                        paragraphEnds[1],
                        paragraphEnds[2],
                        paragraphEnds[3],
                        paragraphEnds[4],
                        paragraphEnds[5],
                        paragraphEnds[6],
                        end
                    },
                    new Dictionary<int, byte[]> {
                        [0] = outerCellPapx,
                        [1] = innerCellPapx,
                        [2] = innerTerminatingPapx,
                        [3] = outerCellPapx,
                        [4] = outerCellPapx,
                        [5] = outerRowPapx
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithBookmarkedSimpleNestedTable(
                string text,
                int textOffset,
                int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int[] paragraphEnds = GetFirstTableParagraphEnds(text, textOffset, 8);
                int end = textOffset + (text.Length * 2);
                byte[] outerCellPapx = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2416, 1));
                byte[] innerCellPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateInt32ParagraphSprm(0x6649, 2),
                    CreateParagraphSprm(0x244B, 1));
                byte[] innerTerminatingPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateInt32ParagraphSprm(0x6649, 2),
                    CreateParagraphSprm(0x244B, 1),
                    CreateParagraphSprm(0x244C, 1));
                byte[] outerRowPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateParagraphSprm(0x2417, 1),
                    CreateTableDefinitionSprm(new[] { 1440, 2880 }));
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] {
                        textOffset,
                        paragraphEnds[0],
                        paragraphEnds[1],
                        paragraphEnds[2],
                        paragraphEnds[3],
                        paragraphEnds[4],
                        paragraphEnds[5],
                        paragraphEnds[6],
                        paragraphEnds[7],
                        end
                    },
                    new Dictionary<int, byte[]> {
                        [0] = outerCellPapx,
                        [1] = outerCellPapx,
                        [2] = innerCellPapx,
                        [3] = innerTerminatingPapx,
                        [4] = outerCellPapx,
                        [5] = outerCellPapx,
                        [6] = outerRowPapx
                    },
                    initialPapxOffset: 0x120);

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static void AppendBookmarkTables(
                ref byte[] tableStream,
                byte[] wordDocumentStream,
                string name,
                int startCharacter,
                int endCharacter,
                int terminalCharacter) {
                byte[] nameTable = CreateBookmarkNameTable(name);
                byte[] startPlc = CreateBookmarkStartPlc(startCharacter, terminalCharacter);
                byte[] endPlc = CreateBookmarkEndPlc(endCharacter, terminalCharacter);

                int nameTableOffset = tableStream.Length;
                int startPlcOffset = nameTableOffset + nameTable.Length;
                int endPlcOffset = startPlcOffset + startPlc.Length;
                Array.Resize(ref tableStream, endPlcOffset + endPlc.Length);
                Buffer.BlockCopy(nameTable, 0, tableStream, nameTableOffset, nameTable.Length);
                Buffer.BlockCopy(startPlc, 0, tableStream, startPlcOffset, startPlc.Length);
                Buffer.BlockCopy(endPlc, 0, tableStream, endPlcOffset, endPlc.Length);

                WriteInt32(wordDocumentStream, 0x142, nameTableOffset);
                WriteInt32(wordDocumentStream, 0x146, nameTable.Length);
                WriteInt32(wordDocumentStream, 0x14A, startPlcOffset);
                WriteInt32(wordDocumentStream, 0x14E, startPlc.Length);
                WriteInt32(wordDocumentStream, 0x152, endPlcOffset);
                WriteInt32(wordDocumentStream, 0x156, endPlc.Length);
            }

            private static byte[] CreateBookmarkNameTable(string name) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, 0xFFFF);
                WriteUInt16(stream, 1);
                WriteUInt16(stream, 0);
                WriteUInt16(stream, checked((ushort)name.Length));
                byte[] nameBytes = Encoding.Unicode.GetBytes(name);
                stream.Write(nameBytes, 0, nameBytes.Length);
                return stream.ToArray();
            }

            private static byte[] CreateBookmarkStartPlc(int startCharacter, int terminalCharacter) {
                var plc = new byte[12];
                WriteInt32(plc, 0, startCharacter);
                WriteInt32(plc, 4, terminalCharacter);
                WriteUInt16(plc, 8, 0);
                WriteUInt16(plc, 10, 0);
                return plc;
            }

            private static byte[] CreateBookmarkEndPlc(int endCharacter, int terminalCharacter) {
                var plc = new byte[8];
                WriteInt32(plc, 0, endCharacter);
                WriteInt32(plc, 4, terminalCharacter);
                return plc;
            }

            private static byte[] CreateTableCellPaddingSprm(ushort sprm, byte itcFirst, byte itcLim, byte sideMask, ushort widthTwips) {
                return new[] {
                    (byte)(sprm & 0xFF),
                    (byte)(sprm >> 8),
                    (byte)6,
                    itcFirst,
                    itcLim,
                    sideMask,
                    (byte)0x03,
                    (byte)(widthTwips & 0xFF),
                    (byte)(widthTwips >> 8)
                };
            }

            private static byte[] CreateTableCellSpacingSprm(ushort widthTwips) {
                return CreateTableCellPaddingSprm(0xD633, 0, 1, 0x0F, widthTwips);
            }

            private static byte[] CreateTablePreferredWidthSprm(byte ftsWidth, ushort width) {
                return new[] {
                    (byte)0x14,
                    (byte)0xF6,
                    ftsWidth,
                    (byte)(width & 0xFF),
                    (byte)(width >> 8)
                };
            }

            private static byte[] CreateTableCellShadingSprm(params ushort[] shd80Values) {
                var operand = new List<byte> { checked((byte)(shd80Values.Length * 2)) };
                foreach (ushort shd80 in shd80Values) {
                    operand.Add((byte)(shd80 & 0xFF));
                    operand.Add((byte)(shd80 >> 8));
                }

                return CreateParagraphSprm(0xD609, operand.ToArray());
            }

            private static ushort CreateShd80(byte backgroundIco) {
                return (ushort)(backgroundIco << 5);
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithTwoExplicitTableRows(
                string text,
                int textOffset,
                int papxFkpOffset,
                IReadOnlyList<int> tableCellWidthsTwips,
                IReadOnlyList<ushort> firstRowCellFormattingFlags,
                IReadOnlyList<ushort> secondRowCellFormattingFlags) {
                const int fibLength = 0x1AA;
                byte[] textBytes = Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int[] markerEnds = GetFirstMarkerEnds(text, textOffset, 6);
                int end = textOffset + (text.Length * 2);
                byte[] tableCellPapx = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2416, 1));
                byte[] firstRowPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateParagraphSprm(0x2417, 1),
                    CreateTableDefinitionSprm(tableCellWidthsTwips, firstRowCellFormattingFlags));
                byte[] secondRowPapx = CreateParagraphPropertiesPapx(
                    CreateParagraphSprm(0x2416, 1),
                    CreateParagraphSprm(0x2417, 1),
                    CreateTableDefinitionSprm(tableCellWidthsTwips, secondRowCellFormattingFlags));
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] {
                        textOffset,
                        markerEnds[0],
                        markerEnds[1],
                        markerEnds[2],
                        markerEnds[3],
                        markerEnds[4],
                        markerEnds[5],
                        end
                    },
                    new Dictionary<int, byte[]> {
                        [0] = tableCellPapx,
                        [1] = tableCellPapx,
                        [2] = firstRowPapx,
                        [3] = tableCellPapx,
                        [4] = tableCellPapx,
                        [5] = secondRowPapx
                    },
                    initialPapxOffset: 0x100);

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithDirectCharacterFormatting(string text, int textOffset, int chpxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(chpxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xFA, 21);
                WriteInt32(stream, 0xFE, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int boldStart = textOffset + ("plain ".Length * 2);
                int italicStart = boldStart + ("bold ".Length * 2);
                int paragraphMarkStart = italicStart + ("italic".Length * 2);
                int end = paragraphMarkStart + 2;
                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] { textOffset, boldStart, italicStart, paragraphMarkStart, end },
                    boldRunIndex: 1,
                    italicRunIndex: 2);

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithExtendedCharacterFormatting(string text, int textOffset, int chpxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(chpxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xFA, 21);
                WriteInt32(stream, 0xFE, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int underStart = textOffset + ("plain ".Length * 2);
                int sizedStart = underStart + ("under ".Length * 2);
                int redStart = sizedStart + ("sized ".Length * 2);
                int strikeStart = redStart + ("red ".Length * 2);
                int doubleStrikeStart = strikeStart + ("strike ".Length * 2);
                int outlineStart = doubleStrikeStart + ("double ".Length * 2);
                int shadowStart = outlineStart + ("outline ".Length * 2);
                int embossStart = shadowStart + ("shadow ".Length * 2);
                int imprintStart = embossStart + ("emboss ".Length * 2);
                int hiddenStart = imprintStart + ("imprint ".Length * 2);
                int proofStart = hiddenStart + ("hidden ".Length * 2);
                int capsStart = proofStart + ("proof ".Length * 2);
                int smallCapsStart = capsStart + ("caps ".Length * 2);
                int superStart = smallCapsStart + ("small ".Length * 2);
                int subStart = superStart + ("super ".Length * 2);
                int markStart = subStart + ("sub ".Length * 2);
                int spaceStart = markStart + ("mark ".Length * 2);
                int directStart = spaceStart + ("space ".Length * 2);
                int paragraphMarkStart = directStart + ("direct".Length * 2);
                int end = paragraphMarkStart + 2;
                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] { textOffset, underStart, sizedStart, redStart, strikeStart, doubleStrikeStart, outlineStart, shadowStart, embossStart, imprintStart, hiddenStart, proofStart, capsStart, smallCapsStart, superStart, subStart, markStart, spaceStart, directStart, paragraphMarkStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateSingleSprmChpx(0x2A3E, 1),
                        [2] = CreateSingleSprmChpx(0x4A43, 28, 0),
                        [3] = CreateSingleSprmChpx(0x2A42, 6),
                        [4] = CreateSingleSprmChpx(0x0837, 1),
                        [5] = CreateSingleSprmChpx(0x2A53, 1),
                        [6] = CreateSingleSprmChpx(0x0838, 1),
                        [7] = CreateSingleSprmChpx(0x0839, 1),
                        [8] = CreateSingleSprmChpx(0x0858, 1),
                        [9] = CreateSingleSprmChpx(0x0854, 1),
                        [10] = CreateSingleSprmChpx(0x083C, 1),
                        [11] = CreateSingleSprmChpx(0x0875, 1),
                        [12] = CreateSingleSprmChpx(0x083B, 1),
                        [13] = CreateSingleSprmChpx(0x083A, 1),
                        [14] = CreateSingleSprmChpx(0x2A48, 1),
                        [15] = CreateSingleSprmChpx(0x2A48, 2),
                        [16] = CreateSingleSprmChpx(0x2A0C, 7),
                        [17] = CreateSingleSprmChpx(0x8840, 0x50, 0x00),
                        [18] = CreateSingleSprmChpx(0x6870, 0x33, 0x66, 0x99, 0)
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithFontFamilyFormatting(string text, int textOffset, int chpxFkpOffset, int fontTableLength) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(chpxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xFA, 21);
                WriteInt32(stream, 0xFE, 12);
                WriteInt32(stream, 0x112, 33);
                WriteInt32(stream, 0x116, fontTableLength);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int fontStart = textOffset + ("plain ".Length * 2);
                int paragraphMarkStart = fontStart + ("font".Length * 2);
                int end = paragraphMarkStart + 2;
                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] { textOffset, fontStart, paragraphMarkStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateSingleSprmChpx(0x4A4F, 0, 0)
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphAlignment(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int centerStart = textOffset + ("left\r".Length * 2);
                int rightStart = centerStart + ("center\r".Length * 2);
                int end = rightStart + ("right\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, centerStart, rightStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphAlignmentPapx(1),
                        [2] = CreateParagraphAlignmentPapx(2)
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphSpacingAndIndentation(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int formattedStart = textOffset + ("plain\r".Length * 2);
                int hangingStart = formattedStart + ("formatted\r".Length * 2);
                int end = hangingStart + ("hanging\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, formattedStart, hangingStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0xA413, 0xF0, 0x00),
                            CreateParagraphSprm(0xA414, 0x78, 0x00),
                            CreateParagraphSprm(0x6412, 0x68, 0x01, 0x00, 0x00),
                            CreateParagraphSprm(0x840F, 0xD0, 0x02),
                            CreateParagraphSprm(0x840E, 0x68, 0x01),
                            CreateParagraphSprm(0x8411, 0xF0, 0x00)),
                        [2] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x840F, 0xD0, 0x02),
                            CreateParagraphSprm(0x8411, 0x98, 0xFE))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphPaginationFlags(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int formattedStart = textOffset + ("plain\r".Length * 2);
                int end = formattedStart + ("pagination\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, formattedStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x2405, 1),
                            CreateParagraphSprm(0x2406, 1),
                            CreateParagraphSprm(0x2407, 1),
                            CreateParagraphSprm(0x2431, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphShading(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int shadedStart = textOffset + ("plain\r".Length * 2);
                int end = shadedStart + ("shaded\r".Length * 2);
                ushort redBackground = CreateShd80(backgroundIco: 6);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, shadedStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x442D, (byte)(redBackground & 0xFF), (byte)(redBackground >> 8)))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphBorders(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int borderedStart = textOffset + ("plain\r".Length * 2);
                int end = borderedStart + ("bordered\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, borderedStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x6424, CreateBrc80(sizeEighthPoints: 4, borderType: 0x01, colorIndex: 6, spacePoints: 2)),
                            CreateParagraphSprm(0x6425, CreateBrc80(sizeEighthPoints: 8, borderType: 0x03, colorIndex: 2, spacePoints: 0)),
                            CreateParagraphSprm(0x6426, CreateBrc80(sizeEighthPoints: 5, borderType: 0x06, colorIndex: 1, spacePoints: 0)),
                            CreateParagraphSprm(0x6427, CreateBrc80(sizeEighthPoints: 6, borderType: 0x07, colorIndex: 4, spacePoints: 0)))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphTabStops(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int tabsStart = textOffset + ("plain\r".Length * 2);
                int clearStart = tabsStart + ("tabs\r".Length * 2);
                int end = clearStart + ("clear\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, tabsStart, clearStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(CreateParagraphTabStopsSprm(
                            Array.Empty<int>(),
                            (1440, 0, 0),
                            (2880, 3, 1),
                            (4320, 2, 3))),
                        [2] = CreateParagraphPropertiesPapx(CreateParagraphTabStopsSprm(
                            new[] { 1440 },
                            (2160, 4, 0)))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithSimpleNumberedParagraphs(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int firstListStart = textOffset + ("plain\r".Length * 2);
                int nestedListStart = firstListStart + ("numbered one\r".Length * 2);
                int end = nestedListStart + ("numbered nested\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, firstListStart, nestedListStart, end },
                    new Dictionary<int, byte[]> {
                        [1] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x260A, 0),
                            CreateParagraphSprm(0x460B, 1, 0)),
                        [2] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(0x260A, 1),
                            CreateParagraphSprm(0x460B, 1, 0))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphVerticalCharacterAlignment(string text, int textOffset, int papxFkpOffset, byte alignment) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x4439, alignment, 0))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphOutlineLevel(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2640, 2))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphSuppressLineNumbers(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x240C, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphSuppressAutoHyphens(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x242A, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphContextualSpacing(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x246D, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphMirrorIndents(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2470, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphTypographyProperty(string text, int textOffset, int papxFkpOffset, ushort sprm) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(sprm, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithParagraphBiDi(string text, int textOffset, int papxFkpOffset) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int end = textOffset + textBytes.Length;
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2441, 1))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithStyleLevelCapsDoubleStrikeAndVerticalPosition(string text, int textOffset, int papxFkpOffset, int styleSheetLength) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xA2, 34);
                WriteInt32(stream, 0xA6, styleSheetLength);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                int secondParagraphStart = textOffset + ("caps style\r".Length * 2);
                int thirdParagraphStart = secondParagraphStart + ("small style\r".Length * 2);
                int fourthParagraphStart = thirdParagraphStart + ("super style\r".Length * 2);
                int end = fourthParagraphStart + ("sub style\r".Length * 2);
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, secondParagraphStart, thirdParagraphStart, fourthParagraphStart, end },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x4600, 1, 0)),
                        [1] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x4600, 2, 0)),
                        [2] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x4600, 3, 0)),
                        [3] = CreateParagraphPropertiesPapx(CreateParagraphSprm(0x4600, 4, 0))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithBuiltInStyleLevelFormatting(string text, int textOffset, int papxFkpOffset, int styleSheetLength) {
                return CreateUnicodeWordDocumentStreamWithStyleIndex(text, textOffset, papxFkpOffset, styleSheetLength, 1);
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithStyleIndex(string text, int textOffset, int papxFkpOffset, int styleSheetLength, ushort styleIndex) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(papxFkpOffset + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xA2, 34);
                WriteInt32(stream, 0xA6, styleSheetLength);
                WriteInt32(stream, 0x102, 21);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, textOffset + textBytes.Length },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(
                                0x4600,
                                (byte)(styleIndex & 0xFF),
                                (byte)(styleIndex >> 8)))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateUnicodeWordDocumentStreamWithStyleIndexAndDirectCharacterFormatting(string text, int textOffset, int chpxFkpOffset, int papxFkpOffset, int styleSheetLength, ushort styleIndex, byte[] chpx) {
                const int fibLength = 0x1AA;
                byte[] textBytes = System.Text.Encoding.Unicode.GetBytes(text);
                var stream = new byte[Math.Max(Math.Max(chpxFkpOffset, papxFkpOffset) + 512, textOffset + textBytes.Length)];
                WriteUInt16(stream, 0x00, 0xA5EC);
                WriteUInt16(stream, 0x02, 0x00D9);
                WriteUInt16(stream, 0x0A, 0x0200);
                WriteInt32(stream, 0x4C, text.Length);
                WriteInt32(stream, 0xA2, 46);
                WriteInt32(stream, 0xA6, styleSheetLength);
                WriteInt32(stream, 0xFA, 21);
                WriteInt32(stream, 0xFE, 12);
                WriteInt32(stream, 0x102, 33);
                WriteInt32(stream, 0x106, 12);
                WriteInt32(stream, 0x1A2, 0);
                WriteInt32(stream, 0x1A6, 21);
                Buffer.BlockCopy(textBytes, 0, stream, textOffset, textBytes.Length);

                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] { textOffset, textOffset + textBytes.Length },
                    new Dictionary<int, byte[]> {
                        [0] = chpx
                    });
                WritePapxFkp(
                    stream,
                    papxFkpOffset,
                    new[] { textOffset, textOffset + textBytes.Length },
                    new Dictionary<int, byte[]> {
                        [0] = CreateParagraphPropertiesPapx(
                            CreateParagraphSprm(
                                0x4600,
                                (byte)(styleIndex & 0xFF),
                                (byte)(styleIndex >> 8)))
                    });

                if (stream.Length < fibLength) {
                    Array.Resize(ref stream, fibLength);
                }

                return stream;
            }

            private static byte[] CreateTableStream(int characterCount, int textOffset = 0x200) {
                var table = new byte[21];
                table[0] = 0x02;
                WriteInt32(table, 1, 16);
                WriteInt32(table, 5, 0);
                WriteInt32(table, 9, characterCount);
                WriteUInt16(table, 13, 0);
                WriteUInt32(table, 15, 0x40000000U | ((uint)textOffset * 2U));
                WriteUInt16(table, 19, 0);
                return table;
            }

            private static int AppendCompressedCharacterBinTable(ref byte[] table, int textOffset, int characterCount, int chpxFkpOffset) {
                int offset = table.Length;
                Array.Resize(ref table, offset + 12);
                WriteInt32(table, offset, textOffset);
                WriteInt32(table, offset + 4, textOffset + characterCount);
                WriteInt32(table, offset + 8, chpxFkpOffset / 512);
                return offset;
            }

            private static void WriteFormattedNoteChpxFkp(byte[] stream, int chpxFkpOffset, int textOffset, int documentTextLength, int noteTextLength, int totalTextLength) {
                int boldStart = textOffset + documentTextLength + "plain ".Length;
                int italicStart = boldStart + "bold ".Length;
                int noteParagraphMark = textOffset + documentTextLength + noteTextLength;
                WriteChpxFkp(
                    stream,
                    chpxFkpOffset,
                    new[] {
                        textOffset,
                        boldStart,
                        italicStart,
                        noteParagraphMark,
                        textOffset + totalTextLength
                    },
                    boldRunIndex: 1,
                    italicRunIndex: 2);
            }

            private static string CreateHeaderFooterStoryText(string defaultHeader, string defaultFooter, out byte[] headerFooterPlc) {
                string[] stories = new string[12];
                stories[7] = CreateHeaderFooterStory(defaultHeader);
                stories[9] = CreateHeaderFooterStory(defaultFooter);

                var text = new System.Text.StringBuilder();
                var characterPositions = new List<int>();
                foreach (string? story in stories) {
                    characterPositions.Add(text.Length);
                    text.Append(story);
                }

                characterPositions.Add(text.Length);
                characterPositions.Add(text.Length);
                headerFooterPlc = new byte[characterPositions.Count * 4];
                for (int index = 0; index < characterPositions.Count; index++) {
                    WriteInt32(headerFooterPlc, index * 4, characterPositions[index]);
                }

                return text.ToString();
            }

            private static string CreateHeaderFooterStory(string text) {
                if (string.IsNullOrEmpty(text)) {
                    return string.Empty;
                }

                return text + "\r\r";
            }

            private static byte[] CreateUnicodeTableStreamWithParagraphBinTable(int characterCount, int textOffset, int papxFkpPageNumber) {
                var table = new byte[33];
                table[0] = 0x02;
                WriteInt32(table, 1, 16);
                WriteInt32(table, 5, 0);
                WriteInt32(table, 9, characterCount);
                WriteUInt16(table, 13, 0);
                WriteUInt32(table, 15, unchecked((uint)textOffset));
                WriteUInt16(table, 19, 0);

                int papxPlcOffset = 21;
                WriteInt32(table, papxPlcOffset, textOffset);
                WriteInt32(table, papxPlcOffset + 4, textOffset + (characterCount * 2));
                WriteInt32(table, papxPlcOffset + 8, papxFkpPageNumber);
                return table;
            }

            private static byte[] CreateUnicodeTableStreamWithParagraphBinTableAndStyleSheet(int characterCount, int textOffset, int papxFkpPageNumber, byte[] styleSheet) {
                byte[] table = CreateUnicodeTableStreamWithParagraphBinTable(characterCount, textOffset, papxFkpPageNumber);
                Array.Resize(ref table, table.Length + 1 + styleSheet.Length);
                Buffer.BlockCopy(styleSheet, 0, table, 34, styleSheet.Length);
                return table;
            }

            private static byte[] CreateUnicodeTableStreamWithCharacterAndParagraphBinTablesAndStyleSheet(int characterCount, int textOffset, int chpxFkpPageNumber, int papxFkpPageNumber, byte[] styleSheet) {
                var table = new byte[46 + styleSheet.Length];
                table[0] = 0x02;
                WriteInt32(table, 1, 16);
                WriteInt32(table, 5, 0);
                WriteInt32(table, 9, characterCount);
                WriteUInt16(table, 13, 0);
                WriteUInt32(table, 15, unchecked((uint)textOffset));
                WriteUInt16(table, 19, 0);

                WriteInt32(table, 21, textOffset);
                WriteInt32(table, 25, textOffset + (characterCount * 2));
                WriteInt32(table, 29, chpxFkpPageNumber);
                WriteInt32(table, 33, textOffset);
                WriteInt32(table, 37, textOffset + (characterCount * 2));
                WriteInt32(table, 41, papxFkpPageNumber);
                Buffer.BlockCopy(styleSheet, 0, table, 46, styleSheet.Length);
                return table;
            }

            private static byte[] CreateUnicodeTableStreamWithCharacterBinTableAndFontTable(int characterCount, int textOffset, int chpxFkpPageNumber, byte[] fontTable) {
                byte[] table = CreateUnicodeTableStreamWithCharacterBinTable(characterCount, textOffset, chpxFkpPageNumber);
                Array.Resize(ref table, table.Length + fontTable.Length);
                Buffer.BlockCopy(fontTable, 0, table, 33, fontTable.Length);
                return table;
            }

            private static byte[] CreateFontTable(params string[] fontFamilies) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, checked((ushort)fontFamilies.Length));
                WriteUInt16(stream, 0);
                foreach (string fontFamily in fontFamilies) {
                    byte[] ffn = CreateFfn(fontFamily);
                    stream.WriteByte(checked((byte)ffn.Length));
                    stream.Write(ffn, 0, ffn.Length);
                }

                return stream.ToArray();
            }

            private static byte[] CreateFfn(string fontFamily) {
                byte[] nameBytes = System.Text.Encoding.Unicode.GetBytes(fontFamily + '\0');
                var ffn = new byte[39 + nameBytes.Length];
                ffn[1] = 0x90;
                ffn[2] = 0x01;
                Buffer.BlockCopy(nameBytes, 0, ffn, 39, nameBytes.Length);
                return ffn;
            }

            private static byte[] CreateUnicodeTableStreamWithCharacterBinTable(int characterCount, int textOffset, int chpxFkpPageNumber) {
                var table = new byte[33];
                table[0] = 0x02;
                WriteInt32(table, 1, 16);
                WriteInt32(table, 5, 0);
                WriteInt32(table, 9, characterCount);
                WriteUInt16(table, 13, 0);
                WriteUInt32(table, 15, unchecked((uint)textOffset));
                WriteUInt16(table, 19, 0);

                int chpxPlcOffset = 21;
                WriteInt32(table, chpxPlcOffset, textOffset);
                WriteInt32(table, chpxPlcOffset + 4, textOffset + (characterCount * 2));
                WriteInt32(table, chpxPlcOffset + 8, chpxFkpPageNumber);
                return table;
            }

            private static byte[] CreateStyleSheet(params byte[][] styleRecords) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, 4);
                WriteUInt16(stream, checked((ushort)styleRecords.Length));
                WriteUInt16(stream, 8);

                foreach (byte[] styleRecord in styleRecords) {
                    WriteUInt16(stream, checked((ushort)styleRecord.Length));
                    stream.Write(styleRecord, 0, styleRecord.Length);
                    if ((stream.Position & 1) != 0) {
                        stream.WriteByte(0);
                    }
                }

                return stream.ToArray();
            }

            private static byte[] CreateParagraphStyleRecord(ushort sti, ushort baseStyleIndex, string name, params byte[][] upxs) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, sti);
                WriteUInt16(stream, checked((ushort)((baseStyleIndex << 4) | 1)));
                WriteUInt16(stream, checked((ushort)upxs.Length));
                WriteUInt16(stream, 0);
                WriteXstz(stream, name);

                foreach (byte[] upx in upxs) {
                    WriteUInt16(stream, checked((ushort)upx.Length));
                    stream.Write(upx, 0, upx.Length);
                    if ((stream.Position & 1) != 0) {
                        stream.WriteByte(0);
                    }
                }

                return stream.ToArray();
            }

            private static byte[] CreateStyleParagraphFormatting(params byte[][] sprms) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, 0);
                foreach (byte[] sprm in sprms) {
                    stream.Write(sprm, 0, sprm.Length);
                }

                return stream.ToArray();
            }

            private static byte[] CreateStyleCharacterFormatting(params byte[][] sprms) {
                using var stream = new MemoryStream();
                foreach (byte[] sprm in sprms) {
                    stream.Write(sprm, 0, sprm.Length);
                }

                return stream.ToArray();
            }

            private static byte[] CreateCharacterSprm(ushort sprm, params byte[] operand) {
                return CreateParagraphSprm(sprm, operand);
            }

            private static void WriteXstz(Stream stream, string value) {
                WriteUInt16(stream, checked((ushort)value.Length));
                byte[] bytes = System.Text.Encoding.Unicode.GetBytes(value);
                stream.Write(bytes, 0, bytes.Length);
                WriteUInt16(stream, 0);
            }

            private static void WriteChpxFkp(byte[] stream, int fkpOffset, int[] fileCharacterPositions, int boldRunIndex, int italicRunIndex) {
                const int boldChpxOffset = 0xF0;
                const int italicChpxOffset = 0xF8;
                int runCount = fileCharacterPositions.Length - 1;
                for (int i = 0; i < fileCharacterPositions.Length; i++) {
                    WriteInt32(stream, fkpOffset + (i * 4), fileCharacterPositions[i]);
                }

                int rgbOffset = fkpOffset + (fileCharacterPositions.Length * 4);
                for (int i = 0; i < runCount; i++) {
                    if (i == boldRunIndex) {
                        stream[rgbOffset + i] = boldChpxOffset / 2;
                    } else if (i == italicRunIndex) {
                        stream[rgbOffset + i] = italicChpxOffset / 2;
                    }
                }

                WriteSingleToggleChpx(stream, fkpOffset + boldChpxOffset, 0x0835);
                WriteSingleToggleChpx(stream, fkpOffset + italicChpxOffset, 0x0836);
                stream[fkpOffset + 511] = checked((byte)runCount);
            }

            private static void WriteChpxFkp(byte[] stream, int fkpOffset, int[] fileCharacterPositions, IReadOnlyDictionary<int, byte[]> chpxByRunIndex) {
                int runCount = fileCharacterPositions.Length - 1;
                for (int i = 0; i < fileCharacterPositions.Length; i++) {
                    WriteInt32(stream, fkpOffset + (i * 4), fileCharacterPositions[i]);
                }

                int rgbOffset = fkpOffset + (fileCharacterPositions.Length * 4);
                int chpxOffset = 0xE0;
                for (int i = 0; i < runCount; i++) {
                    if (!chpxByRunIndex.TryGetValue(i, out byte[]? chpx)) {
                        continue;
                    }

                    chpxOffset = AlignToEven(chpxOffset);
                    stream[rgbOffset + i] = checked((byte)(chpxOffset / 2));
                    Buffer.BlockCopy(chpx, 0, stream, fkpOffset + chpxOffset, chpx.Length);
                    chpxOffset += chpx.Length;
                }

                stream[fkpOffset + 511] = checked((byte)runCount);
            }

            private static void WritePapxFkp(byte[] stream, int fkpOffset, int[] fileParagraphPositions, IReadOnlyDictionary<int, byte[]> papxByParagraphIndex) =>
                WritePapxFkp(stream, fkpOffset, fileParagraphPositions, papxByParagraphIndex, initialPapxOffset: 0x180);

            private static void WritePapxFkp(byte[] stream, int fkpOffset, int[] fileParagraphPositions, IReadOnlyDictionary<int, byte[]> papxByParagraphIndex, int initialPapxOffset) {
                const int bxLength = 13;
                int paragraphCount = fileParagraphPositions.Length - 1;
                for (int i = 0; i < fileParagraphPositions.Length; i++) {
                    WriteInt32(stream, fkpOffset + (i * 4), fileParagraphPositions[i]);
                }

                int rgbxOffset = fkpOffset + (fileParagraphPositions.Length * 4);
                int papxOffset = initialPapxOffset;
                for (int i = 0; i < paragraphCount; i++) {
                    if (!papxByParagraphIndex.TryGetValue(i, out byte[]? papx)) {
                        continue;
                    }

                    papxOffset = AlignToEven(papxOffset);
                    stream[rgbxOffset + (i * bxLength)] = checked((byte)(papxOffset / 2));
                    Buffer.BlockCopy(papx, 0, stream, fkpOffset + papxOffset, papx.Length);
                    papxOffset += papx.Length;
                }

                stream[fkpOffset + 511] = checked((byte)paragraphCount);
            }

            private static void WriteSingleToggleChpx(byte[] stream, int offset, ushort sprm) {
                stream[offset] = 3;
                WriteUInt16(stream, offset + 1, sprm);
                stream[offset + 3] = 1;
            }

            private static byte[] CreateSingleSprmChpx(ushort sprm, params byte[] operand) {
                var chpx = new byte[3 + operand.Length];
                chpx[0] = checked((byte)(2 + operand.Length));
                WriteUInt16(chpx, 1, sprm);
                Buffer.BlockCopy(operand, 0, chpx, 3, operand.Length);
                return chpx;
            }

            private static byte[] CreateChpx(params byte[][] sprms) {
                using var stream = new MemoryStream();
                stream.WriteByte(0);
                foreach (byte[] sprm in sprms) {
                    stream.Write(sprm, 0, sprm.Length);
                }

                byte[] chpx = stream.ToArray();
                chpx[0] = checked((byte)(chpx.Length - 1));
                return chpx;
            }

            private static byte[] CreateParagraphAlignmentPapx(byte alignment) {
                return CreateParagraphPropertiesPapx(CreateParagraphSprm(0x2461, alignment));
            }

            private static byte[] CreateParagraphPropertiesPapx(params byte[][] sprms) {
                var grpprl = new List<byte> {
                    0,
                    0
                };

                foreach (byte[] sprm in sprms) {
                    grpprl.AddRange(sprm);
                }

                if (grpprl.Count % 2 != 0) {
                    grpprl.Add(0);
                }

                var papx = new byte[grpprl.Count + 2];
                papx[0] = 0;
                papx[1] = checked((byte)(grpprl.Count / 2));
                grpprl.CopyTo(papx, 2);
                return papx;
            }

            private static byte[] CreateParagraphSprm(ushort sprm, params byte[] operand) {
                var bytes = new byte[2 + operand.Length];
                WriteUInt16(bytes, 0, sprm);
                Buffer.BlockCopy(operand, 0, bytes, 2, operand.Length);
                return bytes;
            }

            private static byte[] CreateInt32ParagraphSprm(ushort sprm, int operand) {
                return CreateParagraphSprm(
                    sprm,
                    (byte)(operand & 0xFF),
                    (byte)((operand >> 8) & 0xFF),
                    (byte)((operand >> 16) & 0xFF),
                    (byte)((operand >> 24) & 0xFF));
            }

            private static int[] GetFirstMarkerEnds(string text, int textOffset, int markerCount) {
                var markerEnds = new List<int>(markerCount);
                for (int index = 0; index < text.Length && markerEnds.Count < markerCount; index++) {
                    if (text[index] == '\a') {
                        markerEnds.Add(textOffset + ((index + 1) * 2));
                    }
                }

                if (markerEnds.Count != markerCount) {
                    throw new InvalidOperationException("The synthetic DOC table fixture does not contain the expected table markers.");
                }

                return markerEnds.ToArray();
            }

            private static int[] GetFirstTableParagraphEnds(string text, int textOffset, int markerCount) {
                var markerEnds = new List<int>(markerCount);
                for (int index = 0; index < text.Length && markerEnds.Count < markerCount; index++) {
                    if (text[index] == '\r' || text[index] == '\a') {
                        markerEnds.Add(textOffset + ((index + 1) * 2));
                    }
                }

                if (markerEnds.Count != markerCount) {
                    throw new InvalidOperationException("The synthetic DOC nested table fixture does not contain the expected paragraph and table markers.");
                }

                return markerEnds.ToArray();
            }

            private static byte[] CreateParagraphTabStopsSprm(int[] clearPositions, params (int Position, byte Alignment, byte Leader)[] addedTabStops) {
                var operand = new List<byte>();
                operand.Add(checked((byte)clearPositions.Length));
                foreach (int position in clearPositions) {
                    AddInt16(operand, position);
                }

                operand.Add(checked((byte)addedTabStops.Length));
                foreach ((int Position, byte Alignment, byte Leader) tabStop in addedTabStops) {
                    AddInt16(operand, tabStop.Position);
                }

                foreach ((int Position, byte Alignment, byte Leader) tabStop in addedTabStops) {
                    operand.Add((byte)(tabStop.Alignment | (tabStop.Leader << 3)));
                }

                if (operand.Count > byte.MaxValue) {
                    throw new InvalidOperationException("Test tab-stop operand is too large.");
                }

                return CreateParagraphSprm(0xC60D, new[] { checked((byte)operand.Count) }.Concat(operand).ToArray());
            }

            private static byte[] CreateTableDefinitionSprm(IReadOnlyList<int> cellWidthsTwips, IReadOnlyList<ushort>? tableCellFormattingFlags = null, IReadOnlyList<byte[]>? tableCellBorderBytes = null, int tableLeftIndentTwips = 0) {
                var remainder = new List<byte>();
                remainder.Add(checked((byte)cellWidthsTwips.Count));
                AddInt16(remainder, tableLeftIndentTwips);
                int edge = tableLeftIndentTwips;
                foreach (int width in cellWidthsTwips) {
                    edge = checked(edge + width);
                    AddInt16(remainder, edge);
                }

                for (int index = 0; index < cellWidthsTwips.Count; index++) {
                    ushort flags = tableCellFormattingFlags != null && index < tableCellFormattingFlags.Count
                        ? tableCellFormattingFlags[index]
                        : (ushort)0;
                    remainder.Add((byte)(flags & 0xFF));
                    remainder.Add((byte)(flags >> 8));
                    AddInt16(remainder, 0);
                    if (tableCellBorderBytes != null && index < tableCellBorderBytes.Count) {
                        if (tableCellBorderBytes[index].Length != 16) {
                            throw new InvalidOperationException("Test TC80 border bytes must contain four BRC80 values.");
                        }

                        remainder.AddRange(tableCellBorderBytes[index]);
                    } else {
                        for (int byteIndex = 4; byteIndex < 20; byteIndex++) {
                            remainder.Add(0);
                        }
                    }
                }

                int cb = checked(remainder.Count + 1);
                var operand = new List<byte> {
                    (byte)(cb & 0xFF),
                    (byte)(cb >> 8)
                };
                operand.AddRange(remainder);
                return CreateParagraphSprm(0xD608, operand.ToArray());
            }

            private static byte[] CreateTableCellBorderBytes(byte[]? top = null, byte[]? left = null, byte[]? bottom = null, byte[]? right = null) {
                return (top ?? CreateBrc80()).Concat(left ?? CreateBrc80()).Concat(bottom ?? CreateBrc80()).Concat(right ?? CreateBrc80()).ToArray();
            }

            private static byte[] CreateBrc80(byte sizeEighthPoints = 0, byte borderType = 0, byte colorIndex = 0, byte spacePoints = 0) {
                return new[] { sizeEighthPoints, borderType, colorIndex, spacePoints };
            }

            private static byte[] CreateTableRowHeightSprm(int rowHeightOperand) {
                var operand = new List<byte>();
                AddInt16(operand, rowHeightOperand);
                return CreateParagraphSprm(0x9407, operand.ToArray());
            }

            private static void AddInt16(List<byte> bytes, int value) {
                short signed = checked((short)value);
                bytes.Add((byte)(signed & 0xFF));
                bytes.Add((byte)(signed >> 8));
            }

            private static int AlignToEven(int value) {
                return value % 2 == 0 ? value : value + 1;
            }

            private static byte[] CreateSummaryInformationPropertySet(DateTime created, DateTime modified) {
                var properties = new List<OleTestProperty> {
                    OleTestProperty.Int16(1, 1200),
                    OleTestProperty.String(2, "Legacy DOC Metadata Title"),
                    OleTestProperty.String(3, "Legacy DOC metadata subject"),
                    OleTestProperty.String(4, "OfficeIMO Legacy Import"),
                    OleTestProperty.String(5, "doc, metadata, officeimo"),
                    OleTestProperty.String(6, "OLE SummaryInformation comments"),
                    OleTestProperty.FileTime(12, created),
                    OleTestProperty.FileTime(13, modified)
                };

                return CreateOlePropertySet(CreateOlePropertySection(properties));
            }

            private static byte[] CreateDocumentSummaryInformationPropertySet() {
                var documentProperties = new List<OleTestProperty> {
                    OleTestProperty.Int16(1, 1200),
                    OleTestProperty.String(2, "Legacy Category"),
                    OleTestProperty.String(14, "Document Manager"),
                    OleTestProperty.String(15, "EvotecIT")
                };
                var customProperties = new List<OleTestProperty> {
                    OleTestProperty.Int16(1, 1200),
                    OleTestProperty.Dictionary(0, new Dictionary<uint, string> {
                        [2] = "ReleaseStatus",
                        [3] = "Reviewed",
                        [4] = "Ticket",
                        [5] = "ArchiveId"
                    }),
                    OleTestProperty.String(2, "Ready"),
                    OleTestProperty.Boolean(3, true),
                    OleTestProperty.Int32(4, 2003),
                    OleTestProperty.Int64(5, 5000000000L)
                };

                return CreateOlePropertySet(CreateOlePropertySection(documentProperties), CreateOlePropertySection(customProperties));
            }

            private static byte[] CreateDocumentSummaryInformationPropertySetWithBinaryCustomProperty() {
                var documentProperties = new List<OleTestProperty> {
                    OleTestProperty.Int16(1, 1200),
                    OleTestProperty.String(2, "Legacy Category")
                };
                var customProperties = new List<OleTestProperty> {
                    OleTestProperty.Int16(1, 1200),
                    OleTestProperty.Dictionary(0, new Dictionary<uint, string> {
                        [2] = "BinaryPayload"
                    }),
                    OleTestProperty.Blob(2, new byte[] { 1, 2, 3, 4 })
                };

                return CreateOlePropertySet(CreateOlePropertySection(documentProperties), CreateOlePropertySection(customProperties));
            }

            private static byte[] CreateOlePropertySet(params byte[][] sections) {
                using var stream = new MemoryStream();
                WriteUInt16(stream, 0xfffe);
                WriteUInt16(stream, 0);
                WriteUInt32(stream, 0);
                stream.Write(new byte[16], 0, 16);
                WriteUInt32(stream, checked((uint)sections.Length));

                int sectionOffset = 28 + sections.Length * 20;
                foreach (byte[] section in sections) {
                    stream.Write(new byte[16], 0, 16);
                    WriteUInt32(stream, checked((uint)sectionOffset));
                    sectionOffset += section.Length;
                }

                foreach (byte[] section in sections) {
                    stream.Write(section, 0, section.Length);
                }

                return stream.ToArray();
            }

            private static byte[] CreateOlePropertySection(IReadOnlyList<OleTestProperty> properties) {
                using var values = new MemoryStream();
                var offsets = new List<uint>(properties.Count);
                foreach (OleTestProperty property in properties) {
                    offsets.Add(checked((uint)(8 + properties.Count * 8 + values.Length)));
                    values.Write(property.ValueBytes, 0, property.ValueBytes.Length);
                    PadToInt32(values);
                }

                using var stream = new MemoryStream();
                WriteUInt32(stream, checked((uint)(8 + properties.Count * 8 + values.Length)));
                WriteUInt32(stream, checked((uint)properties.Count));
                for (int i = 0; i < properties.Count; i++) {
                    WriteUInt32(stream, properties[i].PropertyId);
                    WriteUInt32(stream, offsets[i]);
                }

                byte[] valueBytes = values.ToArray();
                stream.Write(valueBytes, 0, valueBytes.Length);
                return stream.ToArray();
            }

            private static void WriteStream(RootStorage root, string name, byte[] bytes) {
                using CfbStream stream = root.CreateStream(name);
                stream.Write(bytes, 0, bytes.Length);
            }

            private static byte[] EncodeWindows1252(string text) {
                var bytes = new byte[text.Length];
                for (int i = 0; i < text.Length; i++) {
                    char character = text[i];
                    bytes[i] = character <= 0x7F || (character >= 0xA0 && character <= 0xFF)
                        ? (byte)character
                        : (byte)'?';
                }

                return bytes;
            }

            private static void PadToInt32(Stream stream) {
                while (stream.Position % 4 != 0) {
                    stream.WriteByte(0);
                }
            }

            private static void WriteUInt16(Stream stream, ushort value) {
                stream.WriteByte((byte)(value & 0xff));
                stream.WriteByte((byte)((value >> 8) & 0xff));
            }

            private static void WriteUInt32(Stream stream, uint value) {
                stream.WriteByte((byte)(value & 0xff));
                stream.WriteByte((byte)((value >> 8) & 0xff));
                stream.WriteByte((byte)((value >> 16) & 0xff));
                stream.WriteByte((byte)((value >> 24) & 0xff));
            }

            private static void WriteUInt64(Stream stream, ulong value) {
                WriteUInt32(stream, unchecked((uint)(value & 0xffffffffUL)));
                WriteUInt32(stream, unchecked((uint)(value >> 32)));
            }

            private static void WriteUInt16(byte[] bytes, int offset, ushort value) {
                bytes[offset] = (byte)value;
                bytes[offset + 1] = (byte)(value >> 8);
            }

            private static void WriteInt32(byte[] bytes, int offset, int value) {
                bytes[offset] = (byte)value;
                bytes[offset + 1] = (byte)(value >> 8);
                bytes[offset + 2] = (byte)(value >> 16);
                bytes[offset + 3] = (byte)(value >> 24);
            }

            private static void WriteUInt32(byte[] bytes, int offset, uint value) {
                bytes[offset] = (byte)value;
                bytes[offset + 1] = (byte)(value >> 8);
                bytes[offset + 2] = (byte)(value >> 16);
                bytes[offset + 3] = (byte)(value >> 24);
            }

            private readonly struct OleTestProperty {
                private OleTestProperty(uint propertyId, byte[] valueBytes) {
                    PropertyId = propertyId;
                    ValueBytes = valueBytes;
                }

                internal uint PropertyId { get; }

                internal byte[] ValueBytes { get; }

                internal static OleTestProperty Int16(uint id, short value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x0002);
                    WriteUInt16(stream, 0);
                    WriteUInt16(stream, unchecked((ushort)value));
                    WriteUInt16(stream, 0);
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty Int32(uint id, int value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x0003);
                    WriteUInt16(stream, 0);
                    WriteUInt32(stream, unchecked((uint)value));
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty Int64(uint id, long value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x0014);
                    WriteUInt16(stream, 0);
                    WriteUInt64(stream, unchecked((ulong)value));
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty Boolean(uint id, bool value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x000b);
                    WriteUInt16(stream, 0);
                    WriteUInt16(stream, value ? (ushort)0xffff : (ushort)0);
                    WriteUInt16(stream, 0);
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty FileTime(uint id, DateTime value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x0040);
                    WriteUInt16(stream, 0);
                    WriteUInt64(stream, unchecked((ulong)value.ToUniversalTime().ToFileTimeUtc()));
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty String(uint id, string value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x001f);
                    WriteUInt16(stream, 0);
                    WriteUInt32(stream, checked((uint)(value.Length + 1)));
                    byte[] bytes = System.Text.Encoding.Unicode.GetBytes(value + '\0');
                    stream.Write(bytes, 0, bytes.Length);
                    PadToInt32(stream);
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty Blob(uint id, byte[] value) {
                    using var stream = new MemoryStream();
                    WriteUInt16(stream, 0x0041);
                    WriteUInt16(stream, 0);
                    WriteUInt32(stream, checked((uint)value.Length));
                    stream.Write(value, 0, value.Length);
                    PadToInt32(stream);
                    return new OleTestProperty(id, stream.ToArray());
                }

                internal static OleTestProperty Dictionary(uint id, IReadOnlyDictionary<uint, string> names) {
                    using var stream = new MemoryStream();
                    WriteUInt32(stream, checked((uint)names.Count));
                    foreach (KeyValuePair<uint, string> name in names.OrderBy(entry => entry.Key)) {
                        WriteUInt32(stream, name.Key);
                        WriteUInt32(stream, checked((uint)(name.Value.Length + 1)));
                        byte[] bytes = System.Text.Encoding.Unicode.GetBytes(name.Value + '\0');
                        stream.Write(bytes, 0, bytes.Length);
                        PadToInt32(stream);
                    }

                    return new OleTestProperty(id, stream.ToArray());
                }
            }
        }

        private static void AssertSameInstant(DateTime expected, DateTime? actual) {
            Assert.NotNull(actual);
            Assert.Equal(expected.ToUniversalTime(), actual.Value.ToUniversalTime());
        }

        private static void AssertSameInstant(DateTime expected, DateTimeOffset? actual) {
            Assert.NotNull(actual);
            Assert.Equal(expected.ToUniversalTime(), actual.Value.UtcDateTime);
        }

        private static string NormalizeLegacyDocBaselineText(string text) {
            return text.Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd() + "\n";
        }

        private static bool IsLegacyDocCorpusBaselineUpdateRequested() {
            string? value = Environment.GetEnvironmentVariable("OFFICEIMO_UPDATE_LEGACY_DOC_CORPUS_BASELINES");
            return string.Equals(value, "1", StringComparison.Ordinal)
                || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static string GetRelativePath(string relativeTo, string path) {
            Uri baseUri = new Uri(AppendDirectorySeparator(Path.GetFullPath(relativeTo)));
            Uri pathUri = new Uri(Path.GetFullPath(path));
            string relative = Uri.UnescapeDataString(baseUri.MakeRelativeUri(pathUri).ToString());
            return relative.Replace('/', Path.DirectorySeparatorChar);
        }

        private static string AppendDirectorySeparator(string path) {
            if (path.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                || path.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal)) {
                return path;
            }

            return path + Path.DirectorySeparatorChar;
        }

        private static string GetWordTestsProjectRoot() {
            bool updateBaselines = IsLegacyDocCorpusBaselineUpdateRequested();
            var directory = new DirectoryInfo(AppContext.BaseDirectory);
            if (updateBaselines) {
                DirectoryInfo? sourceDirectory = directory;
                while (sourceDirectory != null) {
                    string testAssetsRoot = Path.Combine(sourceDirectory.FullName, "Sources", "OfficeIMO.TestAssets");
                    if (Directory.Exists(Path.Combine(testAssetsRoot, "Documents", "LegacyDocCorpus"))) {
                        return testAssetsRoot;
                    }

                    sourceDirectory = sourceDirectory.Parent;
                }
            }

            while (directory != null) {
                if (Directory.Exists(Path.Combine(directory.FullName, "Documents", "LegacyDocCorpus"))) {
                    return directory.FullName;
                }

                directory = directory.Parent;
            }

            if (updateBaselines) {
                throw new DirectoryNotFoundException("Unable to locate OfficeIMO.TestAssets legacy DOC fixture root from " + AppContext.BaseDirectory);
            }

            return AppContext.BaseDirectory;
        }

        private static void DeleteIfExists(string path) {
            if (File.Exists(path)) {
                File.Delete(path);
            }
        }

        private static OpenXmlElement CreateParagraphProperty(Type propertyType) {
            OpenXmlElement? property = Activator.CreateInstance(propertyType) as OpenXmlElement;
            Assert.NotNull(property);
            return property!;
        }

        private static void AssertParagraphProperty(OpenXmlCompositeElement? paragraphProperties, Type propertyType) {
            Assert.NotNull(paragraphProperties);
            Assert.Contains(paragraphProperties!.ChildElements, element => element.GetType() == propertyType);
        }

        private static byte[] ReadCompoundStream(byte[] compoundBytes, string streamName) {
            Assert.True(
                OfficeCompoundFileReader.TryRead(compoundBytes, out OfficeCompoundFile? compoundFile, out string? error),
                error);
            Assert.True(compoundFile!.Streams.TryGetValue(streamName, out byte[]? stream), $"Compound stream '{streamName}' was not found.");
            return stream!;
        }

        private static void AssertChpxContainsSprmForCharacterRange(byte[] wordDocumentStream, byte[] tableStream, int startCharacter, int length, ushort sprm, params byte[] operand) {
            Assert.True(length > 0);
            int fcMin = BitConverter.ToInt32(wordDocumentStream, 0x18);
            int fcMac = BitConverter.ToInt32(wordDocumentStream, 0x1C);
            int ccpText = BitConverter.ToInt32(wordDocumentStream, 0x4C);
            int ccpFtn = BitConverter.ToInt32(wordDocumentStream, 0x50);
            int ccpHdd = BitConverter.ToInt32(wordDocumentStream, 0x54);
            int ccpEdn = BitConverter.ToInt32(wordDocumentStream, 0x60);
            int storedCharacters = ccpText + ccpFtn + ccpHdd + ccpEdn + ((ccpFtn > 0 || ccpEdn > 0) ? 1 : 0);
            Assert.True(storedCharacters > 0);
            int bytesPerCharacter = (fcMac - fcMin) / storedCharacters;
            Assert.True(bytesPerCharacter == 1 || bytesPerCharacter == 2);

            int targetFcStart = fcMin + (startCharacter * bytesPerCharacter);
            int targetFcEnd = targetFcStart + (length * bytesPerCharacter);
            int fcPlcfBteChpx = BitConverter.ToInt32(wordDocumentStream, 0xFA);
            int lcbPlcfBteChpx = BitConverter.ToInt32(wordDocumentStream, 0xFE);
            Assert.True(fcPlcfBteChpx >= 0);
            Assert.True(lcbPlcfBteChpx >= 12);
            Assert.True(fcPlcfBteChpx + lcbPlcfBteChpx <= tableStream.Length);

            int binCount = (lcbPlcfBteChpx - 4) / 8;
            int bteOffset = fcPlcfBteChpx + ((binCount + 1) * 4);
            byte sprmLow = (byte)(sprm & 0xFF);
            byte sprmHigh = (byte)(sprm >> 8);
            for (int binIndex = 0; binIndex < binCount; binIndex++) {
                int pageNumber = BitConverter.ToInt32(tableStream, bteOffset + (binIndex * 4));
                int pageOffset = pageNumber * 512;
                Assert.True(pageOffset >= 0);
                Assert.True(pageOffset + 512 <= wordDocumentStream.Length);

                int runCount = wordDocumentStream[pageOffset + 511];
                int rgbOffset = pageOffset + ((runCount + 1) * 4);
                Assert.True(rgbOffset + runCount <= pageOffset + 511);
                for (int runIndex = 0; runIndex < runCount; runIndex++) {
                    int fcStart = BitConverter.ToInt32(wordDocumentStream, pageOffset + (runIndex * 4));
                    int fcEnd = BitConverter.ToInt32(wordDocumentStream, pageOffset + ((runIndex + 1) * 4));
                    if (fcStart > targetFcStart || fcEnd < targetFcEnd) {
                        continue;
                    }

                    int chpxOffset = wordDocumentStream[rgbOffset + runIndex] * 2;
                    Assert.True(chpxOffset > 0, $"CHPX run covering character range {startCharacter}-{startCharacter + length} was plain.");
                    int cbGrpprl = wordDocumentStream[pageOffset + chpxOffset];
                    Assert.True(cbGrpprl > 0);
                    Assert.True(pageOffset + chpxOffset + 1 + cbGrpprl <= pageOffset + 511);
                    byte[] grpprl = wordDocumentStream.Skip(pageOffset + chpxOffset + 1).Take(cbGrpprl).ToArray();
                    byte[] expectedPattern = new[] { sprmLow, sprmHigh }.Concat(operand).ToArray();
                    Assert.True(
                        ContainsBytePattern(grpprl, expectedPattern),
                        $"CHPX run covering character range {startCharacter}-{startCharacter + length} did not contain sprm 0x{sprm:X4} with operand 0x{BitConverter.ToString(operand).Replace("-", string.Empty)}.");
                    return;
                }
            }

            Assert.Fail($"No CHPX run covered character range {startCharacter}-{startCharacter + length}.");
        }

        private static void AssertSectionSepxContainsSingleByteSprm(byte[] wordDocumentStream, byte[] tableStream, ushort sprm, byte operand) {
            int fcPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCA);
            int lcbPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCE);
            Assert.True(fcPlcfSed >= 0);
            Assert.True(lcbPlcfSed >= 20);
            Assert.True(fcPlcfSed + lcbPlcfSed <= tableStream.Length);

            int sectionCount = (lcbPlcfSed - 4) / 16;
            Assert.True(sectionCount > 0);
            int sedOffset = fcPlcfSed + ((sectionCount + 1) * 4);
            int fcSepx = BitConverter.ToInt32(tableStream, sedOffset + 2);
            Assert.True(fcSepx > 0);
            Assert.True(fcSepx + 2 <= wordDocumentStream.Length);

            int cbSepx = BitConverter.ToUInt16(wordDocumentStream, fcSepx);
            Assert.True(fcSepx + 2 + cbSepx <= wordDocumentStream.Length);
            byte sprmLow = (byte)(sprm & 0xFF);
            byte sprmHigh = (byte)(sprm >> 8);
            Assert.True(
                ContainsBytePattern(wordDocumentStream.Skip(fcSepx + 2).Take(cbSepx).ToArray(), sprmLow, sprmHigh, operand),
                $"SEPX did not contain sprm 0x{sprm:X4} with operand 0x{operand:X2}.");
        }

        private static void AssertSectionSepxContainsUInt16Sprm(byte[] wordDocumentStream, byte[] tableStream, ushort sprm, ushort operand) {
            int fcPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCA);
            int lcbPlcfSed = BitConverter.ToInt32(wordDocumentStream, 0xCE);
            Assert.True(fcPlcfSed >= 0);
            Assert.True(lcbPlcfSed >= 20);
            Assert.True(fcPlcfSed + lcbPlcfSed <= tableStream.Length);

            int sectionCount = (lcbPlcfSed - 4) / 16;
            Assert.True(sectionCount > 0);
            int sedOffset = fcPlcfSed + ((sectionCount + 1) * 4);
            int fcSepx = BitConverter.ToInt32(tableStream, sedOffset + 2);
            Assert.True(fcSepx > 0);
            Assert.True(fcSepx + 2 <= wordDocumentStream.Length);

            int cbSepx = BitConverter.ToUInt16(wordDocumentStream, fcSepx);
            Assert.True(fcSepx + 2 + cbSepx <= wordDocumentStream.Length);
            byte sprmLow = (byte)(sprm & 0xFF);
            byte sprmHigh = (byte)(sprm >> 8);
            byte operandLow = (byte)(operand & 0xFF);
            byte operandHigh = (byte)(operand >> 8);
            Assert.True(
                ContainsBytePattern(wordDocumentStream.Skip(fcSepx + 2).Take(cbSepx).ToArray(), sprmLow, sprmHigh, operandLow, operandHigh),
                $"SEPX did not contain sprm 0x{sprm:X4} with operand 0x{operand:X4}.");
        }

        private static bool ContainsBytePattern(byte[] bytes, params byte[] pattern) {
            for (int offset = 0; offset <= bytes.Length - pattern.Length; offset++) {
                bool match = true;
                for (int index = 0; index < pattern.Length; index++) {
                    if (bytes[offset + index] != pattern[index]) {
                        match = false;
                        break;
                    }
                }

                if (match) {
                    return true;
                }
            }

            return false;
        }

        // The engine's enums name the same Open XML tokens in Pascal case.
        private static T WordEnum<T>(DocumentFormat.OpenXml.IEnumValue value) where T : struct, Enum =>
            (T)Enum.Parse(typeof(T), value.Value, ignoreCase: true);

        private static SectionMarkValues GetSectionMarkValue(string key) {
            switch (key) {
                case "continuous":
                    return SectionMarkValues.Continuous;
                case "nextColumn":
                    return SectionMarkValues.NextColumn;
                case "nextPage":
                    return SectionMarkValues.NextPage;
                case "evenPage":
                    return SectionMarkValues.EvenPage;
                case "oddPage":
                    return SectionMarkValues.OddPage;
                default:
                    throw new ArgumentOutOfRangeException(nameof(key), key, "Unsupported section mark test key.");
            }
        }
    }
}
