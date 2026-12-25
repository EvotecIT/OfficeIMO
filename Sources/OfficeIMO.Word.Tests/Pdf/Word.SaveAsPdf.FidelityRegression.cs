using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using M = DocumentFormat.OpenXml.Math;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_RejectsCollapsedBorderGridBeforeExpandedOccupancyAllocation() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(17, 1);
        for (int row = 0; row < table.Rows.Count; row++) {
            WordTableCell cell = table.Rows[row].Cells[0];
            cell.Edit(cellXml => cellXml.TableCellProperties!.GridSpan = new GridSpan { Val = 16_384 });
            cell.Borders.TopStyle = WordBorderStyle.Nil;
        }

        Assert.Throws<InvalidDataException>(() => document.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { IncludePageNumbers = false }));
    }

    [Fact]
    public void SaveAsPdf_PositionedTableReservesFollowingTextSpace() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Positioned";
        table.Edit(tableXml => tableXml.TableProperties!.TablePositionProperties = new TablePositionProperties {
            HorizontalAnchor = HorizontalAnchorValues.Margin,
            TablePositionXAlignment = HorizontalAlignmentValues.Right
        });
        document.AddParagraph("Following text");

        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });

        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == "native-positioned-table-wrap-approximation");
        Assert.Contains("Following text", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(result.Value.ToBytes()));
    }

    [Theory]
    // Word 16 PDF exports: a line between two cells goes only when both cells remove it, and none alone removes nothing.
    [InlineData(false, WordBorderStyle.Nil, 0, null, true)]
    [InlineData(true, WordBorderStyle.Nil, 0, null, true)]
    [InlineData(false, WordBorderStyle.Nil, 0, WordBorderStyle.Nil, false)]
    [InlineData(true, WordBorderStyle.Nil, 0, WordBorderStyle.Nil, false)]
    [InlineData(false, WordBorderStyle.None, 0, WordBorderStyle.None, true)]
    [InlineData(true, WordBorderStyle.None, 0, WordBorderStyle.None, true)]
    [InlineData(false, WordBorderStyle.Nil, 0, WordBorderStyle.Single, true)]
    [InlineData(false, WordBorderStyle.Nil, 100, null, true)]
    public void SaveAsPdf_OneSidedBorderOverrideResolvesSharedTableEdge(bool horizontal, WordBorderStyle overrideStyle, int cellSpacingTwips, WordBorderStyle? opposingStyle, bool expectedStroke) {
        string name = $"PdfOneSidedBorder{horizontal}-{overrideStyle}-{cellSpacingTwips}-{opposingStyle}";
        string docPath = Path.Combine(_directoryWithFiles, name + ".docx");
        string pdfPath = Path.Combine(_directoryWithFiles, name + ".pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(horizontal ? 2 : 1, horizontal ? 1 : 2);
            table.Style = WordTableStyle.TableGrid;
            if (cellSpacingTwips > 0) table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points((cellSpacingTwips) / 20D);
            table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                new TopBorder { Val = BorderValues.Nil },
                new BottomBorder { Val = BorderValues.Nil },
                new LeftBorder { Val = BorderValues.Nil },
                new RightBorder { Val = BorderValues.Nil },
                new InsideHorizontalBorder { Val = horizontal ? BorderValues.Single : BorderValues.Nil },
                new InsideVerticalBorder { Val = horizontal ? BorderValues.Nil : BorderValues.Single }));
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Left";
            (horizontal ? table.Rows[1].Cells[0] : table.Rows[0].Cells[1]).Paragraphs[0].Text = "Right";
            if (horizontal) {
                table.Rows[0].Cells[0].Borders.BottomStyle = overrideStyle;
                table.Rows[1].Cells[0].Borders.TopStyle = opposingStyle;
            } else {
                table.Rows[0].Cells[0].Borders.RightStyle = overrideStyle;
                table.Rows[0].Cells[1].Borders.LeftStyle = opposingStyle;
            }
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string text = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Left", text);
        Assert.Contains("Right", text);
        Assert.Equal(expectedStroke, PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)).Contains(" RG", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_HeadingAndTocPreserveInlineEquationAndSimpleField() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfHeadingEquationAndField.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfHeadingEquationAndField.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddTableOfContents();
            WordParagraph heading = document.AddParagraph("Equation ").Style(WordParagraphStyle.Heading1);
            heading.Edit(paragraphXml => {
                paragraphXml.Append(new M.OfficeMath(new M.Run(new M.Text("math-token"))));
                paragraphXml.Append(new SimpleField(new Run(new Text(" 2020") { Space = SpaceProcessingModeValues.Preserve })) {
                    Instruction = " DATE \\@ \"yyyy\" "
                });
            });
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string text = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        // The heading sets the equation, where the minus sign has space around it; the contents entry repeats its text.
        text = text.Replace("math- token", "math-token");
        Assert.True(text.Split(new[] { "Equation math-token 2020" }, StringSplitOptions.None).Length >= 3, text);
    }

    [Theory]
    [InlineData(true, null, true)]
    [InlineData(true, WordBorderStyle.Nil, false)]
    [InlineData(false, WordBorderStyle.Nil, true)]
    public void SaveAsPdf_ConditionalBorderResolvesInheritedSharedTableEdge(bool isNil, WordBorderStyle? neighbour, bool expectedStroke) {
        BorderValues borderStyle = isNil ? BorderValues.Nil : BorderValues.None;
        string docPath = Path.Combine(_directoryWithFiles, $"PdfConditionalSharedEdge{borderStyle}{neighbour}.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, $"PdfConditionalSharedEdge{borderStyle}{neighbour}.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "PdfConditionalSharedEdge";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = styleId },
                new StyleTableProperties(new TableBorders(
                    new TopBorder { Val = BorderValues.Nil },
                    new BottomBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil },
                    new InsideHorizontalBorder { Val = BorderValues.Nil },
                    new InsideVerticalBorder { Val = BorderValues.Single })),
                new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(new TableCellBorders(
                        new RightBorder { Val = borderStyle })))
                { Type = TableStyleOverrideValues.FirstColumn })
            { Type = StyleValues.Table, StyleId = styleId }));

            WordTable table = document.AddTable(1, 2);
            table.Edit(tableXml => tableXml.TableProperties!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstColumn = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Conditional left";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Conditional right";
            table.Rows[0].Cells[1].Borders.LeftStyle = neighbour;
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string text = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Conditional left", text);
        Assert.Contains("Conditional right", text);
        Assert.Equal(expectedStroke, PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)).Contains(" RG", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_ConditionalOuterBorderOverridesTableGridOnlyWithNil(bool isNil) {
        BorderValues borderStyle = isNil ? BorderValues.Nil : BorderValues.None;
        string docPath = Path.Combine(_directoryWithFiles, $"PdfConditionalOuterEdge{borderStyle}.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, $"PdfConditionalOuterEdge{borderStyle}.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "PdfConditionalOuterEdge";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = styleId },
                new StyleTableProperties(new TableBorders(
                    new TopBorder { Val = BorderValues.Single },
                    new BottomBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil })),
                new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(new TableCellBorders(
                        new TopBorder { Val = borderStyle })))
                { Type = TableStyleOverrideValues.FirstRow })
            { Type = StyleValues.Table, StyleId = styleId }));

            WordTable table = document.AddTable(1, 1);
            table.Edit(tableXml => tableXml.TableProperties!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Outer edge";
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        Assert.Contains("Outer edge", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath));
        Assert.Equal(!isNil, PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)).Contains(" RG", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_MergedCellSharedEdgeResolvesEachNeighborRow() {
        double[] mixed = ExportBorderLengths(WordBorderStyle.Nil, WordBorderStyle.None, "Mixed");
        double[] hidden = ExportBorderLengths(WordBorderStyle.Nil, WordBorderStyle.Nil, "Hidden");
        double[] visible = ExportBorderLengths(WordBorderStyle.None, WordBorderStyle.None, "Visible");

        Assert.Empty(hidden);
        Assert.Single(mixed);
        Assert.True(mixed[0] > 5D && mixed[0] < visible.Sum() - 5D);

        double[] ExportBorderLengths(WordBorderStyle upperBorder, WordBorderStyle lowerBorder, string suffix) {
            string docPath = Path.Combine(_directoryWithFiles, $"PdfMergedSharedEdge{suffix}.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, $"PdfMergedSharedEdge{suffix}.pdf");
            using (WordDocument document = WordDocument.Create(docPath)) {
                WordTable table = document.AddTable(2, 2);
                table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                    new TopBorder { Val = BorderValues.Nil },
                    new BottomBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil },
                    new InsideHorizontalBorder { Val = BorderValues.Nil },
                    new InsideVerticalBorder { Val = BorderValues.Single }));
                table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(32.5D);
                table.Rows[1].Height = global::OfficeIMO.OfficeLength.Points(42.5D);
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Merged";
                table.Rows[0].Cells[0].MergeVertically(1);
                table.Rows[0].Cells[1].Paragraphs[0].Text = "Upper";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Lower";
                table.Rows[0].Cells[0].Borders.RightStyle = WordBorderStyle.Nil;
                table.Rows[0].Cells[1].Borders.LeftStyle = upperBorder;
                table.Rows[1].Cells[1].Borders.LeftStyle = lowerBorder;
                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
            }

            string operators = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
            return Regex.Matches(operators, @"(?<x>-?\d+(?:\.\d+)?) (?<top>-?\d+(?:\.\d+)?) m\s+\k<x> (?<bottom>-?\d+(?:\.\d+)?) l")
                .Cast<Match>()
                .Select(match => Math.Abs(
                    double.Parse(match.Groups["top"].Value, CultureInfo.InvariantCulture) -
                    double.Parse(match.Groups["bottom"].Value, CultureInfo.InvariantCulture)))
                .ToArray();
        }
    }

    [Fact]
    public void SaveAsPdf_MergedCellSharedEdgeResolvesEachNeighborColumn() {
        double[] mixed = ExportBorderLengths(WordBorderStyle.Nil, WordBorderStyle.None, "Mixed");
        double[] hidden = ExportBorderLengths(WordBorderStyle.Nil, WordBorderStyle.Nil, "Hidden");
        double[] visible = ExportBorderLengths(WordBorderStyle.None, WordBorderStyle.None, "Visible");

        Assert.Empty(hidden);
        Assert.Single(mixed);
        Assert.True(mixed[0] > 5D && mixed[0] < visible.Sum() - 5D);

        double[] ExportBorderLengths(WordBorderStyle leftBorder, WordBorderStyle rightBorder, string suffix) {
            string docPath = Path.Combine(_directoryWithFiles, $"PdfMergedHorizontalSharedEdge{suffix}.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, $"PdfMergedHorizontalSharedEdge{suffix}.pdf");
            using (WordDocument document = WordDocument.Create(docPath)) {
                WordTable table = document.AddTable(2, 2);
                table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                    new TopBorder { Val = BorderValues.Nil },
                    new BottomBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil },
                    new InsideHorizontalBorder { Val = BorderValues.Single },
                    new InsideVerticalBorder { Val = BorderValues.Nil }));
                table.Rows[0].Cells[0].Paragraphs[0].Text = "Merged";
                table.Rows[0].Cells[0].MergeHorizontally(1);
                table.Rows[1].Cells[0].Paragraphs[0].Text = "Left";
                table.Rows[1].Cells[1].Paragraphs[0].Text = "Right";
                table.Rows[0].Cells[0].Borders.BottomStyle = WordBorderStyle.Nil;
                table.Rows[1].Cells[0].Borders.TopStyle = leftBorder;
                table.Rows[1].Cells[1].Borders.TopStyle = rightBorder;
                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
            }

            string operators = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
            return Regex.Matches(operators, @"(?<left>-?\d+(?:\.\d+)?) (?<y>-?\d+(?:\.\d+)?) m\s+(?<right>-?\d+(?:\.\d+)?) \k<y> l")
                .Cast<Match>()
                .Select(match => Math.Abs(
                    double.Parse(match.Groups["left"].Value, CultureInfo.InvariantCulture) -
                    double.Parse(match.Groups["right"].Value, CultureInfo.InvariantCulture)))
                .ToArray();
        }
    }

    [Fact]
    public void SaveAsPdf_SplitMergedCellBorderSegmentsStayWithinTheirPageFragment() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfSplitMergedBorderSegments.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfSplitMergedBorderSegments.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 2);
            table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                new TopBorder { Val = BorderValues.Nil },
                new BottomBorder { Val = BorderValues.Nil },
                new LeftBorder { Val = BorderValues.Nil },
                new RightBorder { Val = BorderValues.Nil },
                new InsideHorizontalBorder { Val = BorderValues.Single },
                new InsideVerticalBorder { Val = BorderValues.Nil }));
            table.Rows[0].Cells[0].Paragraphs[0].Text = string.Join(" ", Enumerable.Repeat("Merged continuation", 100));
            table.Rows[0].Cells[0].MergeHorizontally(1);
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Left";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "Right";
            table.Rows[0].Cells[0].Borders.BottomStyle = WordBorderStyle.Nil;
            table.Rows[1].Cells[0].Borders.TopStyle = WordBorderStyle.Nil;
            table.Rows[1].Cells[1].Borders.TopStyle = WordBorderStyle.None;
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            });
        }

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(pdfPath);
        Assert.True(pdf.NumberOfPages > 1);
        string operators = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Match[] horizontalLines = Regex.Matches(operators, @"(?<left>-?\d+(?:\.\d+)?) (?<y>-?\d+(?:\.\d+)?) m\s+(?<right>-?\d+(?:\.\d+)?) \k<y> l")
            .Cast<Match>().ToArray();
        Assert.NotEmpty(horizontalLines);
        Assert.All(horizontalLines, line => Assert.True(
            double.Parse(line.Groups["right"].Value, CultureInfo.InvariantCulture) >
            double.Parse(line.Groups["left"].Value, CultureInfo.InvariantCulture),
            "A split merged cell emitted a zero or reversed horizontal border."));
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    [InlineData(3, true)]
    [InlineData(4, false)]
    [InlineData(5, true)]
    [InlineData(6, true)]
    [InlineData(7, true)]
    [InlineData(8, true)]
    public void SaveAsPdf_TableBorderVisibility_FollowsWordOverrides(int borderMode, bool expectedStroke) {
        string docPath = Path.Combine(_directoryWithFiles, $"PdfBorderVisibility{borderMode}.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, $"PdfBorderVisibility{borderMode}.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(2, 2);
            if (borderMode == 0 || borderMode == 3 || borderMode == 7) {
                table.Edit(tableXml => tableXml.TableProperties!.TableStyle?.Remove());
            } else {
                table.Style = WordTableStyle.TableGrid;
            }
            if (borderMode == 4) {
                table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                    new TopBorder { Val = BorderValues.Nil },
                    new BottomBorder { Val = BorderValues.Nil },
                    new LeftBorder { Val = BorderValues.Nil },
                    new RightBorder { Val = BorderValues.Nil },
                    new InsideHorizontalBorder { Val = BorderValues.Nil },
                    new InsideVerticalBorder { Val = BorderValues.Nil }));
            } else if (borderMode == 5) {
                table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(
                    new TopBorder { Val = BorderValues.Nil }));
            } else if (borderMode == 7 || borderMode == 8) {
                table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders());
            }
            for (int row = 0; row < 2; row++) {
                for (int column = 0; column < 2; column++) {
                    WordTableCell cell = table.Rows[row].Cells[column];
                    cell.Paragraphs[0].Text = $"Cell {row}{column}";
                    if (borderMode == 2 || borderMode == 6) {
                        WordBorderStyle hidden = borderMode == 2 ? WordBorderStyle.Nil : WordBorderStyle.None;
                        cell.Borders.TopStyle = hidden;
                        cell.Borders.BottomStyle = hidden;
                        cell.Borders.LeftStyle = hidden;
                        cell.Borders.RightStyle = hidden;
                    }
                }
            }
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                DefaultTableBorders = borderMode == 3 || borderMode == 7
            });
        }

        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Cell 00", pdfText);
        Assert.Contains("Cell 11", pdfText);
        string operators = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Equal(expectedStroke, operators.Contains(" RG", StringComparison.Ordinal));
        if (borderMode == 0) {
            Assert.DoesNotContain("0.95 0.95 0.95 rg", operators);
        }
    }

    [Fact]
    public void SaveAsPdf_PreservesSimpleFieldResultsWithinParagraphAndTableCell() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfSimpleDateFields.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfSimpleDateFields.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            document.Properties.Created = new DateTime(2020, 1, 3);
            WordParagraph paragraph = document.AddParagraph("Issued ");
            paragraph.Edit(paragraphXml => paragraphXml.Append(new SimpleField(new Run(new Text("stale-date") { Space = SpaceProcessingModeValues.Preserve })) {
                Instruction = " DATE \\@ \"yyyy-MM-dd\" "
            }));
            paragraph.AddText(" approved");

            WordTable table = document.AddTable(1, 1);
            WordParagraph cellParagraph = table.Rows[0].Cells[0].Paragraphs[0];
            cellParagraph.Text = "Cell date ";
            cellParagraph.Edit(paragraphXml => paragraphXml.Append(new SimpleField(new Run(new Text("stale-created") { Space = SpaceProcessingModeValues.Preserve })) {
                Instruction = " CREATEDATE \\@ \"yyyy-MM-dd\" "
            }));
            cellParagraph.AddText(" done");

            WordFieldUpdateReport report = document.UpdateFields(new WordFieldUpdateOptions {
                CurrentDateTime = new DateTime(2020, 1, 2)
            });
            Assert.Equal(2, report.UpdatedCount);
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Issued 2020-01-02 approved", pdfText);
        // The authored narrow cell can wrap its field and following text.
        string normalizedText = string.Join(" ", pdfText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
        Assert.Contains("Cell date 2020-01-03 done", normalizedText);
    }

    [Fact]
    public void SaveAsPdf_FieldRefreshIsOptInAndUsesSuppliedDate() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Issued ");
        paragraph.Edit(paragraphXml => {
            paragraphXml.Append(new SimpleField(new Run(new Text("cached-date"))) {
                Instruction = " DATE \\@ \"yyyy-MM-dd\" "
            });
            paragraphXml.Append(new SimpleField(new Run(new Text("cached-sequence"))) {
                Instruction = " SEQ Figure "
            });
        });

        string cached = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Contains("cached-date", cached);

        byte[] refreshed = document.ToPdf(new WordPdfExportOptions {
            DateTimeFields = WordDateTimeFieldMode.Refresh,
            CurrentDateTime = new DateTime(2026, 9, 29)
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        Assert.Contains("2026-09-29", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(refreshed));
        Assert.DoesNotContain("cached-date", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(refreshed));
        Assert.Contains("cached-sequence", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(refreshed));
        // The refresh applies to the rendered copy; the caller's document keeps its cached results.
        Assert.Contains(document.InspectFields(), field => field.ResultText == "cached-date");
        Assert.DoesNotContain(document.InspectFields(), field => field.ResultText == "2026-09-29");
    }

    [Fact]
    public void SaveAsPdf_UnderlinesTheSpaceWithinAnUnderlinedWordRun() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Elite Performance").UnderlineStyle = OfficeTextDecorationStyle.Single;

        string operators = PdfOperatorSearchText.From(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        // One stroke covers both words and the space between them.
        Match stroke = Assert.Single(Regex.Matches(operators, @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S").Cast<Match>());
        double width = double.Parse(stroke.Groups["end"].Value, CultureInfo.InvariantCulture) - double.Parse(stroke.Groups["start"].Value, CultureInfo.InvariantCulture);
        Assert.InRange(width, 75D, 110D);
    }

    [Fact]
    public void SaveAsPdf_WordsUnderlineIntentionallyLeavesTheSpaceClear() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Elite Performance").UnderlineStyle = OfficeTextDecorationStyle.Words;

        string operators = PdfOperatorSearchText.From(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        MatchCollection strokes = Regex.Matches(operators, @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        Assert.Equal(2, strokes.Count);
        double firstEnd = double.Parse(strokes[0].Groups["end"].Value, CultureInfo.InvariantCulture);
        double secondStart = double.Parse(strokes[1].Groups["start"].Value, CultureInfo.InvariantCulture);
        Assert.True(secondStart - firstEnd > 1);
    }

    [Fact]
    public void SaveAsPdf_FieldRefreshWorksFromReadOnlySourceWithoutSavingIt() {
        string path = Path.Combine(_directoryWithFiles, "PdfDateFieldReadOnly.docx");
        using (WordDocument authored = WordDocument.Create(path)) {
            authored.AddParagraph().Edit(paragraphXml => paragraphXml.Append(new SimpleField(new Run(new Text("cached-date"))) {
                Instruction = " DATE \\@ \"yyyy-MM-dd\" "
            }));
            authored.AddParagraph().Edit(paragraphXml => paragraphXml.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" DATE \\@ \"yyyy-MM-dd\" ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("cached-complex-date")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            authored.Save();
        }

        using (WordDocument source = WordDocument.Load(path, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
            byte[] pdf = source.ToPdf(new WordPdfExportOptions {
                DateTimeFields = WordDateTimeFieldMode.Refresh,
                CurrentDateTime = new DateTime(2026, 9, 29)
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            Assert.Contains("2026-09-29", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdf));
            Assert.DoesNotContain("cached-complex-date", OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdf));
        }
        using WordDocument reopened = WordDocument.Load(path);
        Assert.Contains(reopened.InspectFields(), field => field.ResultText == "cached-date");
        Assert.Contains(reopened.InspectFields(), field => field.ResultText == "cached-complex-date");
    }

    [Fact]
    public void SaveAsPdf_DoesNotRenderInstructionFromMixedRunWithEmptyResult() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfEmptyFieldResultVisibility.pdf");
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body ").Edit(paragraphXml => paragraphXml.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Text("Hidden body instruction"),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new FieldChar { FieldCharType = FieldCharValues.End })));
        WordParagraph cell = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        cell.Edit(paragraphXml => paragraphXml.Append(new Run(
            new FieldChar { FieldCharType = FieldCharValues.Begin },
            new Text("Hidden cell instruction"),
            new FieldChar { FieldCharType = FieldCharValues.Separate },
            new FieldChar { FieldCharType = FieldCharValues.End })));

        document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Body", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden body instruction", pdfText, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden cell instruction", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_DoesNotRenderSimpleFieldInsideComplexInstruction() {
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfComplexInstructionNestedField.pdf");
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(paragraphXml => paragraphXml.Append(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new SimpleField(new Run(new Text("Hidden"))) { Instruction = " PAGE " },
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new SimpleField(new Run(new Text("Visible"))) { Instruction = " PAGE " },
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });

        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.DoesNotContain("Hidden", pdfText, StringComparison.Ordinal);
        Assert.Contains("Visible", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PreservesSimpleFieldResultsInListAndTocHeading() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfSimpleFieldsListToc.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfSimpleFieldsListToc.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            document.AddTableOfContents();
            WordParagraph heading = document.AddParagraph("Release ").Style(WordParagraphStyle.Heading1);
            heading.Edit(paragraphXml => paragraphXml.Append(new SimpleField(new Run(new Text("2020") { Space = SpaceProcessingModeValues.Preserve })) {
                Instruction = " DATE \\@ \"yyyy\" "
            }));
            WordParagraph listItem = document.AddList(WordListStyle.Numbered).AddItem("Due ");
            listItem.Edit(paragraphXml => paragraphXml.Append(new SimpleField(new Run(new Text("2020-01-02") { Space = SpaceProcessingModeValues.Preserve })) {
                Instruction = " DATE \\@ \"yyyy-MM-dd\" "
            }));
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.True(pdfText.Split(new[] { "Release 2020" }, StringSplitOptions.None).Length >= 3);
        Assert.Contains("Due 2020-01-02", pdfText);
    }

    [Fact]
    public void SaveAsPdf_ConditionalNilBordersSuppressInheritedGrid() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfConditionalNilBorders.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfConditionalNilBorders.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            const string styleId = "PdfConditionalNilGrid";
            WordPartXml.EditStyles(document, styles => styles.Append(new Style(
                new StyleName { Val = styleId },
                new StyleTableProperties(new TableBorders(
                    new TopBorder { Val = BorderValues.Single },
                    new BottomBorder { Val = BorderValues.Single },
                    new LeftBorder { Val = BorderValues.Single },
                    new RightBorder { Val = BorderValues.Single },
                    new InsideHorizontalBorder { Val = BorderValues.Single },
                    new InsideVerticalBorder { Val = BorderValues.Single })),
                new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(new TableCellBorders(
                        new TopBorder { Val = BorderValues.Nil },
                        new BottomBorder { Val = BorderValues.Nil },
                        new LeftBorder { Val = BorderValues.Nil },
                        new RightBorder { Val = BorderValues.Nil })))
                { Type = TableStyleOverrideValues.FirstRow })
            { Type = StyleValues.Table, StyleId = styleId }));

            WordTable table = document.AddTable(1, 1);
            table.Edit(tableXml => tableXml.TableProperties!.TableStyle = new TableStyle { Val = styleId });
            table.ConditionalFormattingFirstRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Hidden conditional grid";
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions { IncludePageNumbers = false });
        }

        string pdfText = OfficeIMO.Pdf.PdfTextExtractor.ExtractAllText(pdfPath);
        Assert.Contains("Hidden conditional", pdfText);
        Assert.Contains("grid", pdfText);
        Assert.DoesNotContain(" RG", PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath)));
    }

    [Fact]
    public void SaveAsPdf_DirectNilSidePreservesConfiguredCellBorderColor() {
        string docPath = Path.Combine(_directoryWithFiles, "PdfConfiguredCellBorder.docx");
        string pdfPath = Path.Combine(_directoryWithFiles, "PdfConfiguredCellBorder.pdf");
        using (WordDocument document = WordDocument.Create(docPath)) {
            WordTable table = document.AddTable(1, 1);
            table.Edit(tableXml => tableXml.TableProperties!.TableStyle?.Remove());
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Paragraphs[0].Text = "Configured blue border";
            cell.Borders.TopStyle = WordBorderStyle.Nil;
            document.Save();
            document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                IncludePageNumbers = false,
                PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions {
                    DefaultTableStyle = new OfficeIMO.Pdf.PdfTableStyle {
                        BorderColor = global::OfficeIMO.OfficeColor.Black,
                        BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5D),
                        CellBorders = new Dictionary<(int Row, int Column), OfficeIMO.Pdf.PdfCellBorder> {
                            [(0, 0)] = new OfficeIMO.Pdf.PdfCellBorder {
                                Color = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255),
                                Width = global::OfficeIMO.OfficeLength.Points(2D)
                            }
                        }
                    }
                }
            });
        }

        string operators = PdfOperatorSearchText.From(File.ReadAllBytes(pdfPath));
        Assert.Contains("0 0 1 RG", operators);
        Assert.DoesNotContain("0 0 0 RG", operators);
    }
}
