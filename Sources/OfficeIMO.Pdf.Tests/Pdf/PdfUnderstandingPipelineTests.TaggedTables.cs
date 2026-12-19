using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData(1, 2, 13L, 14L)]
    [InlineData(2, 1, 18L, 32L)]
    public void StructuredRead_ReportsLimitFromFirstFailingSelectedTaggedPage(
        int firstPage, int secondPage, long expectedLimit, long expectedActual) {
        using var created = PdfDocument.Create(
            new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers());
        for (int page = 1; page <= 4; page++) {
            if (page > 1) created.PageBreak();
            int pageNumber = page;
            created.Canvas(canvas => {
                canvas.Structure(PdfCanvasStructureRole.Table, table => table
                    .Structure(PdfCanvasStructureRole.TableRow, row => row
                        .Structure(PdfCanvasStructureRole.TableHeaderCell, cell => Place(cell, "Metric", 40, 40))
                        .Structure(PdfCanvasStructureRole.TableHeaderCell, cell => Place(cell, "Value", 160, 40)))
                    .Structure(PdfCanvasStructureRole.TableRow, row => row
                        .Structure(PdfCanvasStructureRole.TableCell, cell => Place(cell, "Quality", 40, 60))
                        .Structure(PdfCanvasStructureRole.TableCell, cell => Place(cell, "High", 160, 60))));
                canvas.Structure(PdfCanvasStructureRole.Paragraph, paragraph => {
                    if (pageNumber == 1) {
                        // This paragraph exceeds the word limit only after grouping.
                        Place(paragraph, "one two three four five six seven eight nine ten", 40, 120, 420);
                    } else if (pageNumber == 2) {
                        // This page exceeds the run limit during decoding.
                        for (int line = 0; line < 28; line++) Place(paragraph, "dense", 40, 120 + line * 16);
                    } else {
                        Place(paragraph, "ordinary text", 40, 120);
                    }
                });
            });
        }

        using var document = PdfDocument.Load(created.ToBytes());
        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() => document.Read(new PdfLoadOptions {
            IncludeImages = false,
            IncludeFormWidgets = false,
            PageSelector = OfficePageSelector.From(firstPage, secondPage, 3, 4),
            Pipeline = new PdfUnderstandingPipelineOptions { MaxRunsPerPage = 18, MaxWordsPerPage = 13 }
        }));

        Assert.Equal(expectedLimit == 18 ? nameof(PdfUnderstandingPipelineOptions.MaxRunsPerPage) : nameof(PdfUnderstandingPipelineOptions.MaxWordsPerPage), failure.LimitName);
        Assert.Equal(expectedLimit, failure.Limit);
        Assert.Equal(expectedActual, failure.Actual);

        static void Place(PdfPageCanvas canvas, string text, double x, double y, double width = 100D) =>
            canvas.Text(text, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
                global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(16D));
    }

    [Fact]
    public void FastRead_TakesTaggedTablesLikeStructuredAndAllocatesLess() {
        using var created = PdfDocument.Create(
            new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers());
        string[][] rows = {
            new[] { "Region", "Units", "Revenue" },
            new[] { "North", "120", "4,800" },
            new[] { "South", "95", "3,610" },
            new[] { "East", "143", "5,720" },
            new[] { "West", "88", "3,344" }
        };
        created.Canvas(canvas => {
            canvas.Structure(PdfCanvasStructureRole.Paragraph, paragraph => Place(paragraph, "Quarterly sales by region", 40, 40, 300));
            canvas.Structure(PdfCanvasStructureRole.Table, table => {
                for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
                    string[] row = rows[rowIndex];
                    double y = 80 + rowIndex * 20;
                    PdfCanvasStructureRole cellRole = rowIndex == 0 ? PdfCanvasStructureRole.TableHeaderCell : PdfCanvasStructureRole.TableCell;
                    table.Structure(PdfCanvasStructureRole.TableRow, tableRow => {
                        for (int column = 0; column < row.Length; column++) {
                            string text = row[column];
                            double x = 40 + column * 120;
                            tableRow.Structure(cellRole, cell => Place(cell, text, x, y));
                        }
                    });
                }
            });
        });
        using var document = PdfDocument.Load(created.ToBytes());
        var fastOptions = new PdfLoadOptions { Profile = PdfReadProfile.Fast };
        var structuredOptions = new PdfLoadOptions { Profile = PdfReadProfile.Structured };
        PdfDocumentReadResult fast = document.Read(fastOptions);
        PdfDocumentReadResult structured = document.Read(structuredOptions);

        PdfLogicalTable fastTable = Assert.Single(fast.Pages[0].Tables);
        PdfLogicalTable structuredTable = Assert.Single(structured.Pages[0].Tables);
        Assert.Equal("tagged-structure", fastTable.DetectionKind);
        Assert.Equal(structuredTable.DetectionKind, fastTable.DetectionKind);
        Assert.Equal(rows, fastTable.Rows.Select(static row => row.ToArray()));
        Assert.Equal(structuredTable.Rows, fastTable.Rows);
#if NET8_0_OR_GREATER
        long fastBytes = PdfAllocationTestSupport.MeasureMinimumThreadAllocation(() => document.Read(fastOptions));
        long structuredBytes = PdfAllocationTestSupport.MeasureMinimumThreadAllocation(() => document.Read(structuredOptions));
        Assert.True(fastBytes < structuredBytes, $"Fast allocated {fastBytes} bytes, Structured {structuredBytes}.");
#endif

        static void Place(PdfPageCanvas canvas, string text, double x, double y, double width = 100D) =>
            canvas.Text(text, global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y),
                global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(16D));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StructuredRead_ResolvesTaggedTableCellsWithinTheirContentStreams(bool ambiguousPageReference) {
        const string firstStream = """
            /TD << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (First stream) Tj ET EMC
            /TD << /MCID 1 >> BDC BT /F1 12 Tf 50 680 Td (Unique page cell) Tj ET EMC
            """ + "\n";
        const string secondStream = """
            /TD << /MCID 0 >> BDC BT /F1 12 Tf 200 700 Td (Second stream) Tj ET EMC
            /Fx1 Do
            """ + "\n";
        const string formStream = "/TD << /MCID 1 >> BDC BT /F1 12 Tf 200 680 Td (Form cell) Tj ET EMC\n";
        string firstCell = ambiguousPageReference ? "0" : "<< /Type /MCR /Stm 4 0 R /MCID 0 >>";
        byte[] bytes = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 8 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /XObject << /Fx1 7 0 R >> >> /Contents [4 0 R 6 0 R] >>",
            BuildStreamBody(string.Empty, firstStream),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            BuildStreamBody(string.Empty, secondStream),
            BuildStreamBody("/Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >>", formStream),
            "<< /Type /StructTreeRoot /K 9 0 R >>",
            "<< /Type /StructElem /S /Table /P 8 0 R /Pg 3 0 R /K [10 0 R 11 0 R] >>",
            "<< /Type /StructElem /S /TR /P 9 0 R /K [12 0 R 13 0 R] >>",
            "<< /Type /StructElem /S /TR /P 9 0 R /K [14 0 R 15 0 R] >>",
            "<< /Type /StructElem /S /TD /P 10 0 R /K " + firstCell + " >>",
            "<< /Type /StructElem /S /TD /P 10 0 R /K << /Type /MCR /Stm 6 0 R /MCID 0 >> >>",
            "<< /Type /StructElem /S /TD /P 11 0 R /K 1 >>",
            "<< /Type /StructElem /S /TD /P 11 0 R /K << /Type /MCR /Stm 7 0 R /MCID 1 >> >>");

        PdfDocumentReadResult read;
        using (var source = new MemoryStream(bytes, writable: false))
        using (PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { InputMode = PdfInputMode.Seekable })) {
            read = document.Read();
        }

        if (ambiguousPageReference) {
            PdfTaggedTableDiagnostic diagnostic = Assert.Single(read.TaggedTableDiagnostics);
            Assert.Equal(PdfTaggedTableFallbackReason.UnresolvedContent, diagnostic.Reason);
            Assert.DoesNotContain(read.Pages[0].Tables, static table => table.DetectionKind == "tagged-structure");
        } else {
            Assert.Empty(read.TaggedTableDiagnostics);
            PdfLogicalTable table = Assert.Single(read.Pages[0].Tables);
            Assert.Equal("tagged-structure", table.DetectionKind);
            Assert.Collection(table.Rows,
                row => Assert.Equal(new[] { "First stream", "Second stream" }, row),
                row => Assert.Equal(new[] { "Unique page cell", "Form cell" }, row));
            Assert.Equal("Form cell", table.Cells.Single(cell => cell.RowIndex == 1 && cell.ColumnIndex == 1).Text);
            PdfLogicalTextBlock firstLine = Assert.Single(read.Pages[0].TextBlocks,
                static block => block.Text.Contains("First stream", StringComparison.Ordinal));
            Assert.Equal(firstLine.Text, string.Concat(firstLine.Runs.Select(static run => run.Text)));
            Assert.Contains(firstLine.Runs, static run => run.SourceSpan?.Text == "First stream");
        }
    }
}
