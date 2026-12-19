using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// Many generators draw a table's header row in the body font with no fill or rule of its own, so the PDF carries no
/// tag or typography that marks it. A first row of text over a column of numbers or dates is still its header.
/// </summary>
public sealed class PdfTableTypedHeaderContractTests {
    public static TheoryData<string, string[][]> PlainHeaderTables => new() {
        {
            "amounts",
            new[] {
                new[] { "Account", "Owner", "Amount", "Status" },
                new[] { "ACC-001-01", "Owner 02", "1037.25", "Approved" },
                new[] { "ACC-001-02", "Owner 03", "1074.50", "Approved" },
                new[] { "ACC-001-03", "Owner 04", "1111.75", "Pending" }
            }
        },
        {
            "dates",
            new[] {
                new[] { "Milestone", "Due", "Owner" },
                new[] { "Design review", "2026-03-02", "Linnea" },
                new[] { "Pilot", "2026-04-15", "Mikael" },
                new[] { "Rollout", "2026-06-01", "Sofia" }
            }
        },
        {
            "currency",
            new[] {
                new[] { "Item", "Price", "Region" },
                new[] { "Licence", "$1,200.00", "North" },
                new[] { "Support", "$350.00", "South" },
                new[] { "Training", "$90.00", "West" }
            }
        },
        {
            "symbol label",
            new[] {
                new[] { "Item", "#" },
                new[] { "Alpha", "10" },
                new[] { "Beta", "20" },
                new[] { "Gamma", "30" }
            }
        }
    };

    [Theory]
    [MemberData(nameof(PlainHeaderTables))]
    public void PlainFirstRowOverTypedColumnIsTheHeader(string name, string[][] rows) {
        PdfLogicalTable table = ReadSingleTable(CreatePlainTable(rows));
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.True(data.Structure.HasHeaderRow, name);
        Assert.Equal(1, data.Structure.BodyStartRowIndex);
        Assert.Equal(rows[0], data.Columns);
        Assert.Equal(rows[1], data.Rows[0]);
        PdfInferenceEvidence evidence = Assert.Single(data.Structure.SchemaEvidence);
        Assert.Equal("table-header-typed-columns", evidence.Code);
        Assert.True(data.Structure.SchemaConfidence < 0.95D);
    }

    [Fact]
    public void MarkdownWritesThePlainFirstRowAsTheHeaderRow() {
        string[][] rows = PlainHeaderTables.First()[1] as string[][] ?? throw new InvalidOperationException();
        using PdfDocument document = PdfDocument.Load(CreatePlainTable(rows));

        string markdown = document.ExtractMarkdown();

        Assert.Contains("| Account | Owner | Amount | Status |\n| --- | --- | ---: | --- |", markdown.Replace("\r\n", "\n"));
    }

    [Fact]
    public void AllNumericTableHasNoHeader() {
        PdfLogicalTable table = ReadSingleTable(CreatePlainTable(new[] {
            new[] { "2024", "118", "96" },
            new[] { "2025", "124", "101" },
            new[] { "2026", "131", "107" }
        }));

        Assert.False(PdfLogicalTableAnalysis.Analyze(table).HasHeaderRow);
    }

    [Fact]
    public void PhoneNumbersDoNotMakeTheFirstRowAHeader() {
        PdfLogicalTable table = ReadSingleTable(CreatePlainTable(new[] {
            new[] { "Alice", "unlisted" },
            new[] { "Bob", "555-123-4567" },
            new[] { "Carol", "555-987-6543" }
        }));

        Assert.False(PdfLogicalTableAnalysis.Analyze(table).HasHeaderRow);
    }

    [Fact]
    public void TextFirstRowOverTextColumnsHasNoHeader() {
        PdfLogicalTable table = ReadSingleTable(CreatePlainTable(new[] {
            new[] { "Sverige", "Stockholm", "Svealand" },
            new[] { "Norge", "Oslo", "Østlandet" },
            new[] { "Suomi", "Helsinki", "Uusimaa" }
        }));

        Assert.False(PdfLogicalTableAnalysis.Analyze(table).HasHeaderRow);
    }

    [Fact]
    public void InferenceCanBeTurnedOff() {
        string[][] rows = PlainHeaderTables.First()[1] as string[][] ?? throw new InvalidOperationException();
        PdfLogicalTable table = ReadSingleTable(CreatePlainTable(rows),
            new PdfUnderstandingPipelineOptions { InferTableHeaderFromColumnTypes = false });

        PdfLogicalTableStructure structure = PdfLogicalTableAnalysis.Analyze(table);

        Assert.False(structure.HasHeaderRow);
        Assert.Equal(0, structure.BodyStartRowIndex);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void InspectionOfATaggedTableHonorsTheInferenceSetting(bool infer) {
        string[][] rows = PlainHeaderTables.First()[1] as string[][] ?? throw new InvalidOperationException();
        using PdfDocument document = PdfDocument.Load(CreatePlainTable(rows, tagged: true));
        PdfInspectionReadResult inspection = document.ReadForInspection(new PdfLoadOptions {
            Pipeline = new PdfUnderstandingPipelineOptions { InferTableHeaderFromColumnTypes = infer }
        });

        Assert.Equal(infer, PdfLogicalTableAnalysis.Analyze(Assert.Single(inspection.Document.Tables)).HasHeaderRow);
    }

    private static byte[] CreatePlainTable(string[][] rows, bool tagged = false) {
        var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(520), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            };
        if (tagged) options.EnableTaggedPdfCatalogMarkers();
        return PdfDocument.Create(options)
            .Table(rows, style: new PdfTableStyle { HeaderRowCount = 0 })
            .ToBytes();
    }

    private static PdfLogicalTable ReadSingleTable(byte[] pdf, PdfUnderstandingPipelineOptions? pipeline = null) {
        using PdfDocument document = PdfDocument.Load(pdf);
        PdfDocumentReadResult result = document.Read(new PdfLoadOptions { Pipeline = pipeline });
        return Assert.Single(result.Tables);
    }
}
