using System.Globalization;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfContainerAndColumnTests {
    [Fact]
    public void Columns_PageBreakRestartsAtTheFirstColumnAndHonorsThePageLimit() {
        PdfDocument Build(PdfCreateOptions? options = null) => PdfDocument.Create(options).Columns(columns => {
            columns.Paragraph("Left first").ColumnBreak().Paragraph("Right first");
            columns.PageBreak();
            columns.Paragraph("Left second").ColumnBreak().Paragraph("Right second");
        });
        byte[] bytes = Build(new PdfCreateOptions { CompressContentStreams = false }).ToBytes();
        PdfReadDocument read = PdfReadDocument.Open(bytes);
        Assert.Equal(2, read.Pages.Count);
        Assert.Contains("Left first", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Right first", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Left second", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Right second", read.Pages[1].ExtractText(), StringComparison.Ordinal);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => Build(new PdfCreateOptions { MaxGeneratedPages = 1 }).ToBytes());
    }

    [Fact]
    public void Columns_LeadingBreakLeavesTheFirstColumnEmpty() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Columns(columns => columns.ColumnBreak().Paragraph("Right only"),
                new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(24) }).ToBytes();
        using var read = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(1, read.NumberOfPages);
        Assert.Equal(318, read.GetPage(1).Letters[0].StartBaseLine.X, 1);
        Assert.Contains("Right only", read.GetPage(1).Text, StringComparison.Ordinal);
    }

    [Fact]
    public void Columns_DistributesBlocksAcrossEqualFramesAndSupportsExplicitBreak() {
        var options = new PdfCreateOptions();
        byte[] bytes = PdfDocument.Create(options)
            .Columns(columns => {
                columns.Paragraph(paragraph => paragraph.AddText("Left one"));
                columns.Paragraph(paragraph => paragraph.AddText("Left two"));
                columns.ColumnBreak();
                columns.Paragraph(paragraph => paragraph.AddText("Right one"));
            }, new PdfMultiColumnOptions { ColumnCount = 2, Gap = global::OfficeIMO.OfficeLength.Points(24), BalanceLastPage = false })
            .ToBytes();

        IReadOnlyList<PdfLogicalTextBlock> blocks = PdfDocument.Load(bytes).Reader.TextBlocks();
        Assert.Single(blocks, block => block.Text.Contains("Left one", StringComparison.Ordinal));
        Assert.Single(blocks, block => block.Text.Contains("Right one", StringComparison.Ordinal));
        string raw = PdfTestContentText.ReadDecoded(bytes);
        double secondColumnX = options.PageSetup.Margins.Left.ToPoints() + (options.PageSetup.Size.Width.ToPoints() - options.PageSetup.Margins.Left.ToPoints() - options.PageSetup.Margins.Right.ToPoints() + 24D) / 2D;
        Assert.Contains("1 0 0 1 " + options.PageSetup.Margins.Left.ToPoints().ToString(CultureInfo.InvariantCulture) + " ", raw, StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 " + secondColumnX.ToString(CultureInfo.InvariantCulture) + " ", raw, StringComparison.Ordinal);
        Assert.Single(PdfReadDocument.Open(bytes).Pages);
    }

    [Fact]
    public void Container_RendersNestedBlocksWithPaddingBackgroundAndBorder() {
        byte[] bytes = PdfDocument.Create()
            .Container(content => {
                content.H2("Container title");
                content.Paragraph(paragraph => paragraph.AddText("Container body"));
            }, new PdfPanelStyle {
                Background = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.95D, 1D),
                BorderColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1D, 0.2D, 0.4D),
                BorderWidth = global::OfficeIMO.OfficeLength.Points(1.5D),
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(12D), global::OfficeIMO.OfficeLength.Points(10D)),
                MaxWidth = global::OfficeIMO.OfficeLength.Points(300D),
                Alignment = OfficeAlignment.Center
            })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        string text = PdfReadDocument.Open(bytes).ExtractText();
        Assert.Contains("Container title", text, StringComparison.Ordinal);
        Assert.Contains("Container body", text, StringComparison.Ordinal);
        Assert.Contains("0.9 0.95 1 rg", raw, StringComparison.Ordinal);
        Assert.Contains("1.5 w", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void Container_PaginatesAndDecoratesEveryPageFragment() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            },
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
            CompressContentStreams = false
        });

        document.Container(content => {
            for (int index = 1; index <= 24; index++) {
                int marker = index;
                content.Paragraph(paragraph => paragraph.AddText("Decorated fragment line " + marker));
            }
        }, new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.95D, 1D),
            BorderColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1D, 0.2D, 0.4D),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(1.5D),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8D), global::OfficeIMO.OfficeLength.Points(6D), global::OfficeIMO.OfficeLength.Points(8D), global::OfficeIMO.OfficeLength.Points(6D)),
            KeepTogether = false
        });

        byte[] bytes = document.ToBytes();
        PdfReadDocument read = PdfReadDocument.Open(bytes);
        string raw = PdfTestContentText.ReadDecoded(bytes);

        Assert.True(read.Pages.Count >= 2);
        Assert.Contains("Decorated fragment line 1", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Decorated fragment line 24", read.ExtractText(), StringComparison.Ordinal);
        Assert.True(CountOccurrences(raw, "0.9 0.95 1 rg") >= read.Pages.Count);
        Assert.True(CountOccurrences(raw, "1.5 w") >= read.Pages.Count);
    }

    [Fact]
    public void Container_ContinuesDecorationAcrossExplicitPageBreaks() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Container(content => content
                .Paragraph("Before break")
                .PageBreak()
                .Paragraph("After break"), new PdfPanelStyle {
                    Background = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.95D, 1D),
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(6D), global::OfficeIMO.OfficeLength.Points(6D), global::OfficeIMO.OfficeLength.Points(6D), global::OfficeIMO.OfficeLength.Points(6D))})
            .ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(bytes);
        string raw = PdfTestContentText.ReadDecoded(bytes);
        Assert.Equal(2, read.Pages.Count);
        Assert.Contains("Before break", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("After break", read.ExtractText(), StringComparison.Ordinal);
        Assert.True(CountOccurrences(raw, "0.9 0.95 1 rg") >= 2);
    }

    [Fact]
    public void Columns_BalancesOneLongParagraphAtWrappedLineBoundaries() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
                CompressContentStreams = false
            })
            .Columns(columns => columns.Paragraph(paragraph => {
                paragraph.AddText("ColumnLine01");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine02");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine03");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine04");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine05");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine06");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine07");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine08");
            }), new PdfMultiColumnOptions {
                    ColumnCount = 2,
                    Gap = global::OfficeIMO.OfficeLength.Points(20),
                    BalanceLastPage = true,
                    BalanceParagraphLines = true
                })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        PdfReadDocument read = PdfReadDocument.Open(bytes);
        Assert.Single(read.Pages);
        Assert.Contains("ColumnLine01", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("ColumnLine08", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 40 ", raw, StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 220 ", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void Columns_DefaultKeepTogetherParagraphIsNotSplitByLineBalancing() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
                DefaultParagraphStyle = new PdfParagraphStyle {
                    KeepTogether = true
                },
                CompressContentStreams = false
            })
            .Columns(columns => columns.Paragraph(paragraph => {
                paragraph.AddText("KeepLine01");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine02");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine03");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine04");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine05");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine06");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine07");
                paragraph.AddLineBreak();
                paragraph.AddText("KeepLine08");
            }), new PdfMultiColumnOptions {
                    ColumnCount = 2,
                    Gap = global::OfficeIMO.OfficeLength.Points(20),
                    BalanceLastPage = true,
                    BalanceParagraphLines = true
                })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        PdfReadDocument read = PdfReadDocument.Open(bytes);

        Assert.Single(read.Pages);
        Assert.Contains("KeepLine01", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("KeepLine08", read.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 40 ", raw, StringComparison.Ordinal);
        Assert.DoesNotContain("1 0 0 1 220 ", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void Columns_BalancedRichLinesPreserveSpaceBeforeInlineElements() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
                CompressContentStreams = false
            })
            .Columns(columns => columns.Paragraph(paragraph => {
                paragraph.AddText("ColumnLine01 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine02 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine03 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine04 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine05 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine06 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine07 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
                paragraph.AddLineBreak();
                paragraph.AddText("ColumnLine08 ");
                paragraph.AddInlineBox(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(8));
                paragraph.AddText("after");
            }), new PdfMultiColumnOptions {
                    ColumnCount = 2,
                    Gap = global::OfficeIMO.OfficeLength.Points(20),
                    BalanceLastPage = true,
                    BalanceParagraphLines = true
                })
            .ToBytes();

        string text = PdfReadDocument.Open(bytes).ExtractText();

        for (int index = 1; index <= 8; index++) {
            string marker = "ColumnLine" + index.ToString("D2") + " after";
            Assert.Contains(marker, text, StringComparison.Ordinal);
            Assert.DoesNotContain(marker.Replace(" ", string.Empty), text, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Columns_BalancedJustifiedParagraphPreservesSoftWrapJustification() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
                CompressContentStreams = false
            })
            .Columns(columns => columns.Paragraph(paragraph => paragraph.AddText(
                "Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec romeo sierra tango uniform victor whiskey xray yankee zulu " +
                "amber bronze copper denim emerald fuchsia garnet hazel ivory jade khaki lilac magenta navy ochre peach quartz ruby silver teal umber violet wheat yellow zinc"),
                alignment: OfficeAlignment.Justify), new PdfMultiColumnOptions {
                    ColumnCount = 2,
                    Gap = global::OfficeIMO.OfficeLength.Points(20),
                    BalanceLastPage = true,
                    BalanceParagraphLines = true
                })
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        double[] wordSpacings = raw
            .Split('\n')
            .Select(line => line.Trim())
            .Where(line => line.EndsWith(" Tw", StringComparison.Ordinal))
            .Select(line => double.TryParse(
                line.Substring(0, line.Length - 3),
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out double spacing) ? spacing : 0D)
            .ToArray();

        Assert.Contains(wordSpacings, spacing => spacing > 0.001D);
        Assert.Contains("1 0 0 1 40 ", raw, StringComparison.Ordinal);
        Assert.Contains("1 0 0 1 220 ", raw, StringComparison.Ordinal);
    }

    private static int CountOccurrences(string value, string token) {
        int count = 0;
        int offset = 0;
        while ((offset = value.IndexOf(token, offset, StringComparison.Ordinal)) >= 0) {
            count++;
            offset += token.Length;
        }

        return count;
    }
}
