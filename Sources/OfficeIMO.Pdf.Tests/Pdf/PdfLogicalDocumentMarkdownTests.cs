using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentReadResultTests {
    [Fact]
    public void ToMarkdown_RendersLogicalHeadingsParagraphsListsTablesAndImages() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .H1("Logical Heading")
            .Paragraph(p => p.AddText("Logical readback marker."))
            .Bullets(new[] { "Detected logical bullet" })
            .Table(new[] {
                new[] { "Code", "Name", "Qty" },
                new[] { "A-100", "Alpha", "2" },
                new[] { "B-200", "Beta", "14" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(170), global::OfficeIMO.OfficeLength.Points(60) },
                HeaderRowCount = 1,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .Image(CreateMinimalRgbPng(), 18, 18)
            .Paragraph(p => p.AddText("Text after the picture."))
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });

        string markdown = logical.ExtractMarkdown();
        string normalizedMarkdown = Normalize(markdown);

        Assert.Contains("# Logical Heading", markdown, StringComparison.Ordinal);
        Assert.Contains("Logicalreadbackmarker.", normalizedMarkdown, StringComparison.Ordinal);
        Assert.Contains("-Detectedlogicalbullet", normalizedMarkdown, StringComparison.Ordinal);
        Assert.Contains("| Code | Name | Qty |", markdown, StringComparison.Ordinal);
        Assert.Contains("| --- | --- | ---: |", markdown, StringComparison.Ordinal);
        Assert.Contains("| A-100 | Alpha | 2 |", markdown, StringComparison.Ordinal);
        Assert.Contains("](data:image/png;base64,", markdown, StringComparison.Ordinal);
        string picture = markdown.Substring(markdown.IndexOf("base64,", StringComparison.Ordinal) + "base64,".Length);
        int pictureEnd = picture.IndexOf(')');
        Assert.True(OfficeImageReader.TryIdentify(new MemoryStream(Convert.FromBase64String(picture.Substring(0, pictureEnd))), null, out OfficeImageInfo pictureInfo));
        Assert.Equal(OfficeImageFormat.Png, pictureInfo.Format);
        Assert.Contains("Text after the picture.", picture.Substring(pictureEnd), StringComparison.Ordinal);
        Assert.DoesNotContain("[Image:", markdown, StringComparison.Ordinal);
        AssertContainsInOrder(normalizedMarkdown,
            "#LogicalHeading",
            "Logicalreadbackmarker.",
            "-Detectedlogicalbullet",
            "|Code|Name|Qty|",
            "](data:image/png;base64,");

        string withoutImages = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions {
            ImageExportMode = PdfLogicalMarkdownImageExportMode.None
        });
        Assert.DoesNotContain("data:image/", withoutImages, StringComparison.Ordinal);
        Assert.DoesNotContain("[Image:", withoutImages, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_IndentsNestedItemsUnderTheirOrderedParents() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "IWorkCorpus", "native-exports", "list-counter-explicit-v15.4-pages.pdf");
        using PdfDocument document = PdfDocument.Load(path);
        string markdown = document.Read().ExtractMarkdown().Replace("\r\n", "\n");

        Assert.Contains("7. Value\n\n   5. Child five\n8. Parent eight\n   1. Child reset\n   2. Child second",
            markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_RightAlignsNumericTableColumns() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Item", "Qty", "Amount" },
                new[] { "Service", "2", "$125.50" },
                new[] { "Discount", "1", "(10.00)" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(130), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(90) },
                HeaderRowCount = 1
            })
            .ToBytes();

        string markdown = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).ExtractMarkdown();

        Assert.Contains("| Item | Qty | Amount |", markdown, StringComparison.Ordinal);
        Assert.Contains("| --- | ---: | ---: |", markdown, StringComparison.Ordinal);
        Assert.Contains("| Service | 2 | $125.50 |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void TableAnalysis_ExposesColumnProfilesForAdapters() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Code", "Qty", "Mixed" },
                new[] { "A-100", "2", "123" },
                new[] { "B-200", "14", "n/a" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(90) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).Pages[0].Tables);

        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);
        Assert.Equal(3, data.ColumnProfiles.Count);
        Assert.Equal(new[] { "Code", "Qty", "Mixed" }, data.Columns);
        Assert.Equal(PdfLogicalTableColumnKind.Text, data.ColumnProfiles[0].Kind);
        Assert.Equal(PdfLogicalTableColumnKind.Numeric, data.ColumnProfiles[1].Kind);
        Assert.Equal(PdfLogicalTableColumnKind.Mixed, data.ColumnProfiles[2].Kind);
        Assert.Equal("Qty", data.ColumnProfiles[1].Name);
        Assert.False(data.IsNumericColumn(0));
        Assert.True(data.IsNumericColumn(1));
        Assert.False(data.IsNumericColumn(2));
        Assert.Equal(2, data.ColumnProfiles[1].NonEmptyCellCount);
        Assert.Equal(2, data.ColumnProfiles[1].NumericCellCount);
        Assert.Equal(0.5d, data.ColumnProfiles[2].Confidence);
    }

    [Fact]
    public void TableAnalysis_RecoversGeneratedHeaderBandForColumnProfiles() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(380)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .H1("Revenue Readback Diagnostics")
            .Paragraph(paragraph => paragraph.AddText("Image geometry and table confidence marker."))
            .Table(new[] {
                new[] { "Metric", "Score", "Owner" },
                new[] { "Renewal quality", "97", "Finance" },
                new[] { "Pipeline coverage", "84", "Sales" },
                new[] { "Risk burn-down", "76", "Operations" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(110) },
                HeaderRowCount = 1,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).Pages[0].Tables);

        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);
        PdfLogicalTableColumnProfile scoreProfile = Assert.Single(data.ColumnProfiles, profile => profile.Name == "Score");

        Assert.Equal(new[] { "Metric", "Score", "Owner" }, data.Columns);
        Assert.Equal(3, data.Rows.Count);
        Assert.Equal(new[] { "Renewal quality", "97", "Finance" }, data.Rows[0]);
        Assert.True(data.Diagnostics.HasGeometry);
        Assert.True(data.Diagnostics.Width > 0);
        Assert.True(data.Diagnostics.Height > 0);
        Assert.True(data.Diagnostics.Confidence >= 0.95D);
        Assert.NotEmpty(data.Diagnostics.Evidence);
        Assert.Equal(0.95D, data.Diagnostics.SchemaConfidence, 3);
        Assert.Equal(1D, data.Diagnostics.CellCompleteness, 3);
        Assert.Equal(1D, data.Diagnostics.ColumnGeometryConfidence, 3);
        Assert.Equal(PdfLogicalTableColumnKind.Numeric, scoreProfile.Kind);
        Assert.Equal(3, scoreProfile.NumericCellCount);
        Assert.Equal(1D, scoreProfile.Confidence, 3);
    }

    [Fact]
    public void TableAnalysis_PreservesOrdinaryTwoColumnTableHeaders() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Name", "Age" },
                new[] { "Alice", "42" },
                new[] { "Bob", "37" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(80) },
                HeaderRowCount = 1
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).Pages[0].Tables);

        PdfLogicalTableStructure structure = PdfLogicalTableAnalysis.Analyze(table);
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.True(structure.HasHeaderRow);
        Assert.Equal(PdfLogicalTableSchemaKind.HeaderRow, structure.SchemaKind);
        Assert.InRange(structure.SchemaConfidence, 0.8D, 1D);
        Assert.NotEmpty(structure.SchemaEvidence);
        Assert.Equal(new[] { "Name", "Age" }, structure.Columns);
        Assert.Equal(1, structure.BodyStartRowIndex);
        Assert.Equal(new[] { "Name", "Age" }, data.Columns);
        Assert.Equal(new[] { "Alice", "42" }, data.Rows[0]);
        Assert.True(data.IsNumericColumn(1));
    }

    [Fact]
    public void TableAnalysis_KeepsMixedNumericFirstRowsAsBodyRows() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Product A", "10", "20" },
                new[] { "Product B", "11", "21" },
                new[] { "Product C", "12", "22" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(70) },
                HeaderRowCount = 0
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).Pages[0].Tables);

        PdfLogicalTableStructure structure = PdfLogicalTableAnalysis.Analyze(table);
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.False(structure.HasHeaderRow);
        Assert.Equal(0, structure.BodyStartRowIndex);
        Assert.Equal(new[] { "", "", "" }, data.Columns);
        Assert.Equal(new[] { "Product A", "10", "20" }, data.Rows[0]);
    }

    [Fact]
    public void TableAnalysis_DoesNotPromoteAnAllTextDataRowWithoutStructuralHeaderEvidence() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Sverige", "Stockholm" },
                new[] { "Norge", "Oslo" },
                new[] { "Suomi", "Helsinki" }
            }, style: new PdfTableStyle {
                HeaderRowCount = 0,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(150) }
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf).Tables);
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.False(data.Structure.HasHeaderRow);
        Assert.Equal(0, data.Structure.BodyStartRowIndex);
        Assert.Equal(new[] { "", "" }, data.Columns);
        Assert.Equal(new[] { "Sverige", "Stockholm" }, data.Rows[0]);
    }

    [Fact]
    public void TableAnalysis_PreservesStructurallyEstablishedNumericDuplicateAndBlankHeaders() {
        PdfLogicalTable table = PdfLogicalTable.From(
            1,
            new PdfUnderstandingTableCandidate(
                "test-geometry",
                100D,
                20D,
                new[] {
                    new PdfUnderstandingTableColumn(0D, 100D),
                    new PdfUnderstandingTableColumn(100D, 200D),
                    new PdfUnderstandingTableColumn(200D, 300D)
                },
                new IReadOnlyList<string>[] {
                    new[] { "1", "1", "" },
                    new[] { "A", "B", "C" },
                    new[] { "D", "E", "F" }
                },
                Array.Empty<PdfUnderstandingLine>(),
                evidence: new[] {
                    new PdfInferenceEvidence(
                        "table-header-emphasis",
                        "The first row has distinct source typography.",
                        0.9D)
                }));
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.True(data.Structure.HasHeaderRow);
        Assert.Equal(PdfLogicalTableSchemaKind.HeaderRow, data.Structure.SchemaKind);
        Assert.Equal(new[] { "1", "1", "" }, data.Columns);
        Assert.Equal(new[] { "A", "B", "C" }, data.Rows[0]);
        Assert.Contains(data.Structure.SchemaEvidence, static evidence => evidence.Code == "table-header-emphasis");
    }

    [Fact]
    public void TableAnalysis_UsesDistinctHeaderTypographyWithoutHeaderVocabulary() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Område", "Ansvarig" },
                new[] { "Norr", "Linnea" },
                new[] { "Söder", "Mikael" }
            }, style: new PdfTableStyle {
                HeaderRowCount = 1,
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(150) }
            })
            .ToBytes();

        PdfLogicalTable table = Assert.Single(PdfDocumentReadResult.Load(pdf).Tables);
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.True(data.Structure.HasHeaderRow);
        Assert.Equal(new[] { "Område", "Ansvarig" }, data.Columns);
        Assert.Equal(new[] { "Norr", "Linnea" }, data.Rows[0]);
    }

    [Fact]
    public void TableAnalysis_ReportsHeaderlessTwoColumnShapeAsUnknown() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .KeyValueTable(new[] {
                new PdfKeyValueRow("InvoiceId", "INV-001"),
                new PdfKeyValueRow("Customer", "Evotec"),
                new PdfKeyValueRow("Due", "2026-06-30")
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(170) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });

        PdfLogicalTable table = Assert.Single(logical.Pages[0].Tables);
        PdfLogicalTableStructure structure = PdfLogicalTableAnalysis.Analyze(table);

        Assert.Equal(2, structure.ColumnCount);
        Assert.Equal(new[] { "", "" }, structure.Columns);
        Assert.Equal(0, structure.BodyStartRowIndex);
        Assert.Equal(3, structure.TotalBodyRowCount);
        Assert.False(structure.HasHeaderRow);
        Assert.Equal(PdfLogicalTableSchemaKind.Unknown, structure.SchemaKind);
        Assert.Equal(0D, structure.SchemaConfidence);
        Assert.Contains(structure.SchemaEvidence, static evidence => evidence.Code == "table-schema-unknown");
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table, maxRows: 2);
        Assert.Equal(new[] { "", "" }, data.Columns);
        Assert.Equal(2, data.Rows.Count);
        Assert.Equal(3, data.TotalRowCount);
        Assert.True(data.Truncated);
        Assert.Equal(new[] { "InvoiceId", "INV-001" }, data.Rows[0]);
        PdfLogicalTableExtraction extraction = Assert.Single(PdfLogicalTableAnalysis.ExtractTables(logical, maxRows: 2));
        Assert.Equal(0, extraction.PageIndex);
        Assert.Equal(1, extraction.PageNumber);
        Assert.Equal(0, extraction.TableIndex);
        Assert.Equal(table.DetectionKind, extraction.DetectionKind);
        Assert.True(extraction.Data.Truncated);

        string markdown = logical.ExtractMarkdown();
        Assert.Contains("|  |  |", markdown, StringComparison.Ordinal);
        Assert.Contains("| InvoiceId | INV-001 |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_EscapesMarkdownControlSyntaxFromPdfText() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Paragraph(p => p.AddText("# Literal heading marker"))
            .Paragraph(p => p.AddText("[not a link](https://example.test)"))
            .ToBytes();

        string markdown = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).ExtractMarkdown();

        string normalized = Normalize(markdown);
        Assert.Contains("\\#Literalheadingmarker", normalized, StringComparison.Ordinal);
        Assert.Contains("\\[notalink\\](https://example.test)", normalized, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ToMarkdown_DoesNotDuplicateLeaderRows(bool includeSecondRow) {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Paragraph(p => p.AddText("Chapter One ........ 3"));
        if (includeSecondRow) document.Paragraph(p => p.AddText("Chapter Two ........ 5"));

        string markdown = PdfDocumentReadResult.Load(document.ToBytes(), new PdfTextLayoutOptions {
            ForceSingleColumn = true
        }).ExtractMarkdown();

        Assert.True(CountOccurrences(markdown, "Chapter One") == 1, markdown);
        if (includeSecondRow) Assert.True(CountOccurrences(markdown, "Chapter Two") == 1, markdown);
    }

    [Fact]
    public void ToMarkdown_ListsDirectDestinationLinkAnnotationsOnlyInListStyle() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildDirectDestinationLinkPdf());

        string listed = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions {
            IncludeLinkAnnotations = true,
            LinkStyle = PdfLogicalMarkdownLinkStyle.List
        });
        string inline = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });

        Assert.Contains("[Link: Direct destination link -> page 1, FitRectangle, left 10, bottom 20, right 90, top 144]", listed, StringComparison.Ordinal);
        Assert.DoesNotContain("[Link:", inline, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_ListsNamedActionLinkAnnotationsOnlyInListStyle() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildNamedActionLinkPdf());

        string listed = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions {
            IncludeLinkAnnotations = true,
            LinkStyle = PdfLogicalMarkdownLinkStyle.List
        });
        string inline = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });

        Assert.Contains("[Link: Next page action -> named action NextPage]", listed, StringComparison.Ordinal);
        Assert.DoesNotContain("[Link:", inline, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_InlinesWebLinksOnTheirTextAndDropsInternalLinkLines() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) })
            .RichBullets(new[] { new PdfListItem("Results section", "ResultsAnchor") })
            .Paragraph(p => {
                p.AddText("The source is on ");
                p.AddHyperlink("the project site", "https://officeimo.com/pdf");
                p.AddText(" and the scores are in ");
                p.AddBookmarkLink("the results", "ResultsAnchor");
                p.AddText(".");
            })
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf);

        string inline = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });
        string listed = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions {
            IncludeLinkAnnotations = true,
            LinkStyle = PdfLogicalMarkdownLinkStyle.List
        });

        Assert.Contains("The source is on [the project site](https://officeimo.com/pdf) and the scores are in the results.", inline, StringComparison.Ordinal);
        Assert.DoesNotContain("[Link:", inline, StringComparison.Ordinal);
        Assert.Matches(@"\[Link: [^\]]+\]\(https://officeimo\.com/pdf\)", listed);
        Assert.Matches(@"\[Link: [^\]]+ -> ResultsAnchor\]", listed);
    }

    [Fact]
    public void ToMarkdown_InlinesAWebLinkOnThePaintedOccurrenceOfRepeatedText() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) })
            .Paragraph(p => {
                p.AddText("Compare the report with the updated ");
                p.AddHyperlink("report", "https://officeimo.com/report");
                p.AddText(" before release.");
            })
            .Paragraph(p => {
                p.AddText("Read ");
                p.AddHyperlink("here", "https://officeimo.com/read");
                p.AddText(" and download ");
                p.AddHyperlink("here", "https://officeimo.com/download");
                p.AddText(".");
            })
            .Paragraph(p => {
                p.AddHyperlink("foo", "https://officeimo.com/foo");
                p.AddText("_bar_");
                p.AddHyperlink("baz", "https://officeimo.com/baz");
            })
            .ToBytes();

        string markdown = PdfDocumentReadResult.Load(pdf).ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });

        Assert.Contains("Compare the report with the updated [report](https://officeimo.com/report) before release.", markdown, StringComparison.Ordinal);
        Assert.Contains("Read [here](https://officeimo.com/read) and download [here](https://officeimo.com/download).", markdown, StringComparison.Ordinal);
        Assert.Contains(@"[foo](https://officeimo.com/foo)\_bar\_[baz](https://officeimo.com/baz)", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void ToMarkdown_PreservesInlineEmphasisAlongsideLinksWhenRequested() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) })
            .Paragraph(paragraph => {
                paragraph.AddText("Read the ");
                paragraph.AddText("release notes").Bold();
                paragraph.AddText(" and the ");
                paragraph.AddText("known issues").Italic();
                paragraph.AddText(" on the ");
                paragraph.AddHyperlink("project page", "https://officeimo.com/pdf");
                paragraph.AddText(".");
            })
            .ToBytes();
        PdfDocumentReadResult read = PdfDocumentReadResult.Load(pdf);

        Assert.Equal("Read the release notes and the known issues on the [project page](https://officeimo.com/pdf).",
            read.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true }));
        Assert.Equal("Read the **release notes** and the *known issues* on the [project page](https://officeimo.com/pdf).",
            read.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true, IncludeInlineEmphasis = true }));
    }

    [Fact]
    public void ToMarkdown_PreservesMarkedListEmphasisAndAvoidsLiteralDelimiters() {
        var document = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) })
            .Paragraph(paragraph => {
                paragraph.AddText("Punctuation a");
                paragraph.AddText("(b)").Bold();
                paragraph.AddText("c and a");
                paragraph.AddText("€b").Bold();
                paragraph.AddText("c remains readable.");
            });
        document.AddNumberedList(new[] {
            new PdfListItem(new[] { new PdfTextRun("First item", bold: true) }),
            new PdfListItem("Second item")
        });

        // The standard font emits the euro sign, but does not qualify its paint bounds.
        string markdown = PdfDocumentReadResult.Load(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))
            .ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeInlineEmphasis = true });

        Assert.Contains("Punctuation a(b)c and a€bc remains readable.", markdown, StringComparison.Ordinal);
        Assert.Contains("1. **First item**", markdown, StringComparison.Ordinal);
        Assert.Contains("2. Second item", markdown, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Alpha Beta", "bi", "<strong>Alpha</strong><em>Beta</em>")]
    [InlineData("Alpha Beta", "ib", "<em>Alpha</em><strong>Beta</strong>")]
    [InlineData("Alpha Beta Gamma", "bib", "<strong>Alpha</strong><em>Beta</em><strong>Gamma</strong>")]
    [InlineData("Alpha Beta Gamma", "bic", "<strong>Alpha</strong><em>Beta</em><em><strong>Gamma</strong></em>")]
    [InlineData("Alpha Beta Gamma", "bin", "<strong>Alpha</strong><em>Beta</em>Gamma")]
    [InlineData("Alpha Beta Gamma", "nbi", "Alpha<strong>Beta</strong><em>Gamma</em>")]
    [InlineData("Alpha Beta Gamma Delta", "nbin", "Alpha<strong>Beta</strong>GammaDelta")]
    [InlineData("Alpha (Beta)", "bi", "<strong>Alpha</strong><em>(Beta)</em>")]
    [InlineData("Alpha: Beta", "bi", "<strong>Alpha:</strong><em>Beta</em>")]
    public void ToMarkdown_PreservesValidEmphasisTransitionsBetweenTouchingRuns(string text, string styles, string expectedHtml) {
        string[] words = text.Split(' ');
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) })
            .Paragraph(paragraph => {
                for (int i = 0; i < styles.Length; i++) {
                    paragraph.AddText(words[i]).Bold(styles[i] is 'b' or 'c').Italic(styles[i] is 'i' or 'c');
                }
            })
            .ToBytes();
        string markdown = PdfDocumentReadResult.Load(pdf)
            .ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeInlineEmphasis = true });
        using var parsed = global::OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);

        Assert.Contains(expectedHtml, parsed.ToHtml(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("a", "😀b", "c", "a😀bc")]
    [InlineData("a", "b😀", "c", "ab😀c")]
    [InlineData("😀", "(b)", "😀", "😀**(b)**😀")]
    public void ToMarkdown_ClassifiesSupplementarySymbolsAtEmphasisBoundaries(
        string before, string bold, string after, string expected) {
        // ActualText provides supplementary characters independently of installed fonts.
        static string Show(string text) =>
            $"/Span << /ActualText <FEFF{BitConverter.ToString(Encoding.BigEndianUnicode.GetBytes(text)).Replace("-", "")}> >> BDC (x) Tj EMC";

        string content = $"BT /F1 10 Tf 20 100 Td {Show(before)} /F2 10 Tf {Show(bold)} /F1 10 Tf {Show(after)} ET";
        byte[] pdf = Encoding.ASCII.GetBytes($"""
            %PDF-1.4
            1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
            2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj
            3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R
                      /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >> endobj
            4 0 obj << /Length {content.Length} >>
            stream
            {content}
            endstream
            endobj
            5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj
            6 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> endobj
            trailer << /Root 1 0 R >>
            %%EOF
            """);
        string markdown = PdfDocumentReadResult.Load(pdf)
            .ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeInlineEmphasis = true });

        Assert.Equal(expected, markdown.Trim());
    }

    [Fact]
    public void ToMarkdown_ListsAContentsEntryLinkToAnotherFileOnce() {
        PdfDocument document = PdfDocument.Create().TableOfContents(new PdfTableOfContentsOptions { MaxLevel = 1 });
        foreach (string title in new[] { "Overview", "Methods", "Results" }) {
            document.Section(title, section => section.Paragraph(title + " body."), new PdfSectionOptions { StartOnNewPage = true });
        }
        // Point the first entry at another file. The replacement keeps the object's length, so the cross-reference stays valid.
        string raw = Encoding.GetEncoding("ISO-8859-1").GetString(document.ToBytes());
        const string internalAction = "/A << /S /GoTo /D (section-1) >>";
        string remoteAction = "/A<</S/GoToR/F(r)/D[0/Fit]>>".PadRight(internalAction.Length);
        Assert.Equal(1, CountOccurrences(raw, internalAction));
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(Encoding.GetEncoding("ISO-8859-1").GetBytes(raw.Replace(internalAction, remoteAction)));
        PdfLogicalListItem entry = Assert.Single(logical.Pages[0].ListItems, item => item.Text == "Overview");
        Assert.True(entry.IsContentsEntry);
        Assert.Equal("r", entry.Link?.RemoteFile);

        string markdown = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });

        // The title cannot carry a link to another file, so the target is listed once instead of being dropped.
        Assert.Equal(1, CountOccurrences(markdown, "[Link: Overview -> remote file r"));
    }

    [Fact]
    public void ToMarkdown_ListsAWebLinkWithoutCoveredTextOncePerTarget() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildRepeatedUriLinkPdf());

        string markdown = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions { IncludeLinkAnnotations = true });

        Assert.Equal(1, CountOccurrences(markdown, "[Link: Report download](https://example.test/report.pdf)"));
    }

    [Fact]
    public void ToMarkdown_RendersRemoteGoToLinkAnnotations() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildRemoteGoToLinkPdf());

        string markdown = logical.ExtractMarkdown(new PdfLogicalMarkdownOptions {
            IncludeLinkAnnotations = true
        });

        Assert.Contains("[Link: Remote report link -> remote file remote-report.pdf, page 2, FitHorizontal, top 144]", markdown, StringComparison.Ordinal);
    }
}
