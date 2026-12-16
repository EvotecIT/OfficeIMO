using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Fact]
    public void PdfDocument_DefaultTextStyleAppliesToFollowingContent() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            })
            .DefaultTextStyle(style => style
                .Font(PdfStandardFont.Helvetica)
                .FontSize(global::OfficeIMO.OfficeLength.Points(16))
                .Color(global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30)))
            .Paragraph(p => p.AddText("FluentTextStyle"))
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double pointSize = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.PointSize)
            .First();
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(pointSize, 15.5, 16.5);
        Assert.Contains("0.039 0.078 0.118 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocument_DefaultTextStyleObjectAppliesToFollowingContentAndSnapshotsInput() {
        var style = new PdfTextStyle {
            Font = PdfStandardFont.Helvetica,
            FontSize = global::OfficeIMO.OfficeLength.Points(16),
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            })
            .DefaultTextStyle(style)
            .Paragraph(p => p.AddText("ObjectTextStyle"))
            .ToBytes();

        style.FontSize = global::OfficeIMO.OfficeLength.Points(8);
        style.Color = global::OfficeIMO.OfficeColor.Black;

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double pointSize = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.PointSize)
            .First();
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(pointSize, 15.5, 16.5);
        Assert.Contains("0.039 0.078 0.118 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocument_DefaultHeadingStyleAppliesToFollowingHeadingsAndSnapshotsInput() {
        var style = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(24),
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .DefaultHeadingStyle(3, style)
            .H3("StyledHeading")
            .Paragraph(p => p.AddText("StyledBody"))
            .ToBytes();

        style.FontSize = global::OfficeIMO.OfficeLength.Points(30);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        style.Color = global::OfficeIMO.OfficeColor.Black;

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double pointSize = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.PointSize)
            .First();
        var lines = GetVisualTextLines(page, 0, 300);
        var headingLine = lines.Single(line => line.Text.Contains("StyledHeading", StringComparison.Ordinal));
        var bodyLine = lines.Single(line => line.Text.Contains("StyledBody", StringComparison.Ordinal));
        double baselineGap = headingLine.BaselineY - bodyLine.BaselineY;
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(pointSize, 11.5, 12.5);
        Assert.InRange(baselineGap, 28, 42);
        Assert.Contains("0.039 0.078 0.118 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void HeadingStyle_BoldFalse_UsesNormalFontResource() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .H1("RegularHeading", style: new PdfHeadingStyle {
                FontSize = global::OfficeIMO.OfficeLength.Points(14),
                Bold = false
            })
            .ToBytes();

        string rawPdf = Encoding.ASCII.GetString(bytes);
        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));

        Assert.Contains("RegularHeading", pdf.GetPage(1).Text);
        Assert.Contains("/BaseFont /Helvetica", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("/Helvetica-Bold", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void Heading_UsesConfiguredSpacingBeforeAndAfter() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(260)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var defaultStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var spacedStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(12),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(18)
        };

        byte[] defaultBytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("BeforeMarker"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) })
            .H2("HeadingMarker", style: defaultStyle)
            .Paragraph(p => p.AddText("AfterMarker"))
            .ToBytes();
        byte[] spacedBytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("BeforeMarker"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) })
            .H2("HeadingMarker", style: spacedStyle)
            .Paragraph(p => p.AddText("AfterMarker"))
            .ToBytes();

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));
        var defaultPage = defaultPdf.GetPage(1);
        var spacedPage = spacedPdf.GetPage(1);

        double defaultHeadingY = FindWordStartY(defaultPage, "HeadingMarker");
        double spacedHeadingY = FindWordStartY(spacedPage, "HeadingMarker");
        double defaultAfterY = FindWordStartY(defaultPage, "AfterMarker");
        double spacedAfterY = FindWordStartY(spacedPage, "AfterMarker");

        Assert.True(defaultHeadingY - spacedHeadingY >= 10, $"Expected heading spacing before to move heading text down. Default y: {defaultHeadingY:0.##}, spaced y: {spacedHeadingY:0.##}.");
        Assert.True(defaultAfterY - spacedAfterY >= 28, $"Expected heading spacing before and after to move following content down. Default y: {defaultAfterY:0.##}, spaced y: {spacedAfterY:0.##}.");
    }

    [Fact]
    public void Heading_SuppressesSpacingBeforeAtPageTop() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var defaultStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var spacedStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(28),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };

        byte[] defaultBytes = PdfDocument.Create(options)
            .H2("TopHeadingMarker", style: defaultStyle)
            .ToBytes();
        byte[] spacedBytes = PdfDocument.Create(options)
            .H2("TopHeadingMarker", style: spacedStyle)
            .ToBytes();

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(1), "TopHeadingMarker");
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(1), "TopHeadingMarker");

        Assert.InRange(Math.Abs(defaultTopY - spacedTopY), 0, 1.5);
    }

    [Fact]
    public void Heading_CanApplySpacingBeforeAtPageTop() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var defaultStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var spacedStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(28),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
            ApplySpacingBeforeAtTop = true
        };

        byte[] defaultBytes = PdfDocument.Create(options)
            .H2("TopHeadingMarker", style: defaultStyle)
            .ToBytes();
        byte[] spacedBytes = PdfDocument.Create(options)
            .H2("TopHeadingMarker", style: spacedStyle)
            .ToBytes();

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(1), "TopHeadingMarker");
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(1), "TopHeadingMarker");

        Assert.True(defaultTopY - spacedTopY >= 26, $"Expected opt-in top spacing to move heading text down. Default y: {defaultTopY:0.##}, spaced y: {spacedTopY:0.##}.");
    }

    [Fact]
    public void Heading_CanApplySpacingBeforeAfterAutomaticPageBreak() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(160)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var defaultStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var spacedStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(24),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0),
            ApplySpacingBeforeAtTop = true
        };

        byte[] defaultBytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("BeforeMarker"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) })
            .Spacer(80)
            .H2("PagedHeadingMarker", style: defaultStyle)
            .ToBytes();
        byte[] spacedBytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("BeforeMarker"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) })
            .Spacer(80)
            .H2("PagedHeadingMarker", style: spacedStyle)
            .ToBytes();

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        Assert.Equal(2, defaultPdf.NumberOfPages);
        Assert.Equal(2, spacedPdf.NumberOfPages);

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(2), "PagedHeadingMarker");
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(2), "PagedHeadingMarker");

        Assert.True(defaultTopY - spacedTopY >= 22, $"Expected opt-in top spacing after a page break to move heading text down. Default y: {defaultTopY:0.##}, spaced y: {spacedTopY:0.##}.");
    }

    [Fact]
    public void RowColumnHeading_SuppressesSpacingBeforeAtColumnTop() {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(220)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };
        var defaultStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var spacedStyle = new PdfHeadingStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12),
            LineHeight = 1,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(28),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };

        byte[] defaultBytes = PdfDocument.Create(options)
            .Compose(document => document.Page(page => page.Content(content => content.Row(row => row.PercentColumn(100, column => column
                .H2("ColumnHeadingMarker", style: defaultStyle))))))
            .ToBytes();
        byte[] spacedBytes = PdfDocument.Create(options)
            .Compose(document => document.Page(page => page.Content(content => content.Row(row => row.PercentColumn(100, column => column
                .H2("ColumnHeadingMarker", style: spacedStyle))))))
            .ToBytes();

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(1), "ColumnHeadingMarker");
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(1), "ColumnHeadingMarker");

        Assert.InRange(Math.Abs(defaultTopY - spacedTopY), 0, 1.5);
    }

    [Theory]
    [InlineData("bullet-list", "ListTopMarker")]
    [InlineData("numbered-list", "ListTopMarker")]
    [InlineData("panel", "PanelTopMarker")]
    [InlineData("horizontal-rule", "AfterFixedMarker")]
    [InlineData("image", "AfterFixedMarker")]
    [InlineData("shape", "AfterFixedMarker")]
    [InlineData("drawing", "AfterFixedMarker")]
    [InlineData("row", "RowTopMarker")]
    public void FlowBlock_SuppressesSpacingBeforeAtPageTop(string blockKind, string marker) {
        byte[] defaultBytes = CreateTopLevelFlowSpacingBeforeProbe(blockKind, 0);
        byte[] spacedBytes = CreateTopLevelFlowSpacingBeforeProbe(blockKind, 28);

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(1), marker);
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(1), marker);

        Assert.InRange(Math.Abs(defaultTopY - spacedTopY), 0, 1.5);
    }

    [Theory]
    [InlineData("bullet-list", "ColumnListMarker")]
    [InlineData("numbered-list", "ColumnListMarker")]
    [InlineData("panel", "ColumnPanelMarker")]
    [InlineData("horizontal-rule", "ColumnAfterFixedMarker")]
    [InlineData("image", "ColumnAfterFixedMarker")]
    [InlineData("shape", "ColumnAfterFixedMarker")]
    [InlineData("drawing", "ColumnAfterFixedMarker")]
    public void RowColumnFlowBlock_SuppressesSpacingBeforeAtColumnTop(string blockKind, string marker) {
        byte[] defaultBytes = CreateColumnFlowSpacingBeforeProbe(blockKind, 0);
        byte[] spacedBytes = CreateColumnFlowSpacingBeforeProbe(blockKind, 28);

        using var defaultPdf = PdfPigDocument.Open(new MemoryStream(defaultBytes));
        using var spacedPdf = PdfPigDocument.Open(new MemoryStream(spacedBytes));

        double defaultTopY = FindWordStartY(defaultPdf.GetPage(1), marker);
        double spacedTopY = FindWordStartY(spacedPdf.GetPage(1), marker);

        Assert.InRange(Math.Abs(defaultTopY - spacedTopY), 0, 1.5);
    }

    [Fact]
    public void PdfDocument_DefaultPanelStyleAppliesToFollowingPanelsAndSnapshotsInput() {
        var style = new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(240, 248, 255),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(20, 40, 60),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0.8),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(14), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(14), global::OfficeIMO.OfficeLength.Points(8)),
            MaxWidth = global::OfficeIMO.OfficeLength.Points(180),
            Alignment = OfficeAlignment.Center,
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(16)
        };
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        };

        byte[] bytes = PdfDocument.Create(options)
            .DefaultPanelStyle(style)
            .PanelParagraph(p => p.AddText("DefaultPanel"))
            .Paragraph(p => p.AddText("AfterPanel"), style: new PdfParagraphStyle {
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
            })
            .ToBytes();

        style.Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(2), style.Padding.Top, global::OfficeIMO.OfficeLength.Points(2), style.Padding.Bottom);
        style.MaxWidth = global::OfficeIMO.OfficeLength.Points(300);
        style.Alignment = OfficeAlignment.Right;
        style.Background = global::OfficeIMO.OfficeColor.Black;

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double panelTextX = FindWordStartX(page, "DefaultPanel");
        double afterPanelY = FindWordStartY(page, "AfterPanel");
        double panelTextY = FindWordStartY(page, "DefaultPanel");
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(panelTextX, 103, 106);
        Assert.True(panelTextY - afterPanelY >= 28, $"Expected default panel spacing to leave visible rhythm. Panel y: {panelTextY:0.##}, after y: {afterPanelY:0.##}.");
        Assert.Contains("0.941 0.973 1 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocument_DefaultHorizontalRuleStyleAppliesToFollowingRulesAndSnapshotsInput() {
        const double fontSize = 10;
        var style = new PdfHorizontalRuleStyle {
            Thickness = global::OfficeIMO.OfficeLength.Points(2),
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(3),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(15)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(fontSize)
            })
            .DefaultHorizontalRuleStyle(style)
            .HR()
            .Paragraph(p => p.AddText("AfterDefaultRule"))
            .ToBytes();

        style.Thickness = global::OfficeIMO.OfficeLength.Points(7);
        style.Color = global::OfficeIMO.OfficeColor.FromRgb(200, 10, 10);
        style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);
        double ruleBottomY = 180 - 20 - 2;
        double paragraphTopY = FindWordStartY(page, "AfterDefaultRule") + fontSize * 0.74;
        double clearance = ruleBottomY - paragraphTopY;

        Assert.True(clearance >= 14, $"Expected default horizontal rule spacing to leave visible rhythm. Clearance: {clearance:0.##}pt.");
        Assert.Contains("0.039 0.078 0.118 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("2 w", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("0.784 0.039 0.039 RG", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void RowColumnHorizontalRule_UsesDefaultHorizontalRuleStyleWhenStyleIsNotProvided() {
        var style = new PdfHorizontalRuleStyle {
            Thickness = global::OfficeIMO.OfficeLength.Points(1.5),
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(4),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(14)
        };

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .DefaultHorizontalRuleStyle(style)
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row =>
                            row.PercentColumn(100, column => column
                                .HorizontalRule()
                                .Paragraph(p => p.AddText("ColumnDefaultRule")))))))
            .ToBytes();

        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.Contains("0.039 0.078 0.118 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("1.5 w", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void PdfDocument_ThemeAppliesReusableDefaultsAndSnapshotsInput() {
        var textStyle = new PdfTextStyle {
            Font = PdfStandardFont.Helvetica,
            FontSize = global::OfficeIMO.OfficeLength.Points(16),
            Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30)
        };
        var paragraphStyle = new PdfParagraphStyle {
            FirstLineIndent = global::OfficeIMO.OfficeLength.Points(24),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var tableStyle = PdfTableStyles.Minimal();
        tableStyle.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(22);
        tableStyle.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(22);
        var theme = new PdfTheme {
            TextStyle = textStyle,
            ParagraphStyle = paragraphStyle,
            TableStyle = tableStyle
        };

        var doc = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            })
            .Theme(theme)
            .Paragraph(p => {
                p.AddText("ThemeFirst");
                p.AddLineBreak();
                p.AddText("ThemeSecond");
            })
            .Table(new[] {
                new[] { "ThemeTable", "Value" },
                new[] { "Row", "1" }
            });

        textStyle.FontSize = global::OfficeIMO.OfficeLength.Points(8);
        textStyle.Color = global::OfficeIMO.OfficeColor.Black;
        paragraphStyle.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(0);
        tableStyle.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0);
        tableStyle.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0);
        theme.TextStyle = new PdfTextStyle {
            Font = PdfStandardFont.Helvetica,
            FontSize = global::OfficeIMO.OfficeLength.Points(8),
            Color = global::OfficeIMO.OfficeColor.Black
        };

        byte[] bytes = doc.ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double pointSize = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.PointSize)
            .First();
        double firstX = FindWordStartX(page, "ThemeFirst");
        double secondX = FindWordStartX(page, "ThemeSecond");
        double tableX = FindWordStartX(page, "ThemeTable");
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(pointSize, 15.5, 16.5);
        Assert.Contains("0.039 0.078 0.118 rg", rawPdf, StringComparison.Ordinal);
        Assert.True(firstX - secondX >= 22, $"Expected theme paragraph style to indent only the first paragraph line. First x: {firstX:0.##}, second x: {secondX:0.##}.");
        Assert.True(tableX - 30 >= 20, $"Expected theme table style padding to affect following tables. Table x: {tableX:0.##}.");
    }

    [Fact]
    public void PdfTheme_WordLikeProvidesGenericDocumentDefaultsAndSnapshotsInput() {
        PdfTheme theme = PdfTheme.WordLike();
        PdfCreateOptions options = new PdfCreateOptions().ApplyTheme(theme);

        theme.TextStyle = new PdfTextStyle {
            Font = PdfStandardFont.Courier,
            FontSize = global::OfficeIMO.OfficeLength.Points(7),
            Color = global::OfficeIMO.OfficeColor.Black
        };
        theme.ParagraphStyle = new PdfParagraphStyle {
            LineHeight = 2,
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        theme.TableStyle = PdfTableStyles.Minimal();

        PdfTheme freshTheme = PdfTheme.WordLike();

        Assert.Equal(PdfStandardFont.Helvetica, options.DefaultFont);
        Assert.Equal(11, options.DefaultFontSize.ToPoints());
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(31, 41, 55), options.DefaultTextColor);
        Assert.Equal(1.15, options.DefaultParagraphStyle!.LineHeight);
        Assert.Equal(8, (options.DefaultParagraphStyle.SpacingAfter?.ToPoints()));
        Assert.True(options.DefaultParagraphStyle.WidowControl);
        Assert.Equal(20, (options.DefaultHeadingStyles!.Level1!.FontSize?.ToPoints()));
        Assert.Equal(16, (options.DefaultHeadingStyles.Level2!.FontSize?.ToPoints()));
        Assert.Equal(13.5, (options.DefaultHeadingStyles.Level3!.FontSize?.ToPoints()));
        Assert.True(options.DefaultHeadingStyles.Level1.KeepWithNext);
        Assert.Equal(18, options.DefaultListStyle!.IndentStart.ToPoints());
        Assert.Equal(6, (options.DefaultListStyle.MarkerGap?.ToPoints()));
        Assert.Equal(8, (options.DefaultListStyle.SpacingAfter?.ToPoints()));
        Assert.Equal(5, options.DefaultTableStyle!.EffectiveCellPaddingLeft);
        Assert.Equal(5, options.DefaultTableStyle.EffectiveCellPaddingTop);
        Assert.Equal(8, options.DefaultPanelStyle!.Padding.Left.ToPoints());
        Assert.Equal(8, options.DefaultPanelStyle.SpacingAfter.ToPoints());
        Assert.Equal(0.7, options.DefaultHorizontalRuleStyle!.Thickness.ToPoints());
        Assert.Equal(8, options.DefaultHorizontalRuleStyle.SpacingAfter.ToPoints());
        Assert.Equal(8, options.DefaultImageStyle!.SpacingAfter.ToPoints());
        Assert.Equal(8, options.DefaultDrawingStyle!.SpacingAfter.ToPoints());
        Assert.Equal(18, (options.DefaultRowStyle!.Gap?.ToPoints()));
        Assert.Equal(8, options.DefaultRowStyle.SpacingAfter.ToPoints());
        Assert.Equal(11, freshTheme.TextStyle!.FontSize.ToPoints());
        Assert.Equal(8, (freshTheme.ParagraphStyle!.SpacingAfter?.ToPoints()));
    }

    [Fact]
    public void PdfTheme_BuiltInVisualProfilesExposeReusableDocumentRhythm() {
        PdfCreateOptions technical = new PdfCreateOptions().ApplyTheme(PdfTheme.TechnicalDocument());
        PdfCreateOptions compact = new PdfCreateOptions().ApplyTheme(PdfTheme.Compact());
        PdfCreateOptions report = new PdfCreateOptions().ApplyTheme(PdfTheme.Report());

        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(15, 23, 42), technical.DefaultTableStyle!.HeaderFill);
        Assert.Equal(9.75, technical.DefaultTableStyle.FontSize?.ToPoints());
        Assert.Equal(1.2, technical.DefaultTableStyle.LineHeight);
        Assert.True(technical.DefaultTableStyle.AutoFitColumns);
        Assert.Equal(9, technical.DefaultPanelStyle!.SpacingAfter.ToPoints());
        Assert.Equal(0.6, technical.DefaultHorizontalRuleStyle!.Thickness.ToPoints());

        Assert.Equal(10, compact.DefaultFontSize.ToPoints());
        Assert.Equal(1.08, compact.DefaultParagraphStyle!.LineHeight);
        Assert.Equal(4, (compact.DefaultParagraphStyle.SpacingAfter?.ToPoints()));
        Assert.Equal(9, compact.DefaultTableStyle!.FontSize?.ToPoints());
        Assert.Equal(14, (compact.DefaultRowStyle!.Gap?.ToPoints()));

        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175), report.DefaultTableStyle!.HeaderFill);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(239, 246, 255), report.DefaultTableStyle.BandedRowFill);
        Assert.Equal(9.25, report.DefaultTableStyle.FontSize?.ToPoints());
        Assert.Equal(21, (report.DefaultHeadingStyles!.Level1!.FontSize?.ToPoints()));
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(30, 64, 175), report.DefaultHeadingStyles.Level2!.Color);
        Assert.Equal(10, report.DefaultPanelStyle!.SpacingAfter.ToPoints());
    }

    [Fact]
    public void PdfDocument_WordLikeThemeRendersReadableMixedFlowRhythm() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(520)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(42), Right = global::OfficeIMO.OfficeLength.Points(42), Top = global::OfficeIMO.OfficeLength.Points(42), Bottom = global::OfficeIMO.OfficeLength.Points(42) }
                }
            })
            .Theme(PdfTheme.WordLike())
            .H1("WordLikeHeading")
            .Paragraph(p => p.AddText("WordLikeBody keeps a comfortable default paragraph rhythm."))
            .Bullets(new[] {
                "WordLikeBulletOne",
                "WordLikeBulletTwo"
            })
            .PanelParagraph(p => p.AddText("WordLikePanel"))
            .HR()
            .Table(new[] {
                new[] { "WordLikeTable", "Value" },
                new[] { "Alpha", "42" }
            })
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double bodyPointSize = FindWordPointSize(page, "WordLikeBody");
        double headingY = FindWordStartY(page, "WordLikeHeading");
        double bodyY = FindWordStartY(page, "WordLikeBody");
        double bulletOneY = FindWordStartY(page, "WordLikeBulletOne");
        double bulletTwoY = FindWordStartY(page, "WordLikeBulletTwo");
        double panelY = FindWordStartY(page, "WordLikePanel");
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(bodyPointSize, 10.5, 11.5);
        Assert.True(headingY - bodyY >= 22, $"Expected Word-like heading/body rhythm. Gap: {headingY - bodyY:0.##}pt.");
        Assert.True(bodyY - bulletOneY >= 20, $"Expected Word-like paragraph/list rhythm. Gap: {bodyY - bulletOneY:0.##}pt.");
        Assert.True(bulletOneY - bulletTwoY >= 12, $"Expected Word-like list item rhythm. Gap: {bulletOneY - bulletTwoY:0.##}pt.");
        Assert.True(bulletTwoY - panelY >= 18, $"Expected Word-like list/panel rhythm. Gap: {bulletTwoY - panelY:0.##}pt.");
        Assert.Contains("0.122 0.161 0.216 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.067 0.094 0.153 rg", rawPdf, StringComparison.Ordinal);
        AssertNoSameBaselineTextCollisions(page, "Word-like theme flow");
    }

    [Fact]
    public void PdfDocument_ReportThemeRendersStrongerTableAndPanelHierarchy() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(520)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(42), Right = global::OfficeIMO.OfficeLength.Points(42), Top = global::OfficeIMO.OfficeLength.Points(42), Bottom = global::OfficeIMO.OfficeLength.Points(42) }
                }
            })
            .Theme(PdfTheme.Report())
            .H1("ReportThemeHeading")
            .H2("ReportThemeSection")
            .Paragraph(p => p.AddText("ReportThemeBody keeps the body calm while tables carry the hierarchy."))
            .PanelParagraph(p => p.AddText("ReportThemePanel"))
            .Table(new[] {
                new[] { "ReportThemeTable", "Value" },
                new[] { "Alpha", "42" },
                new[] { "Beta", "84" }
            })
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);
        double headingY = FindWordStartY(page, "ReportThemeHeading");
        double sectionY = FindWordStartY(page, "ReportThemeSection");
        double bodyY = FindWordStartY(page, "ReportThemeBody");
        double tableY = FindWordStartY(page, "ReportThemeTable");

        Assert.True(headingY - sectionY >= 22, $"Expected report H1/H2 rhythm. Gap: {headingY - sectionY:0.##}pt.");
        Assert.True(sectionY - bodyY >= 18, $"Expected report H2/body rhythm. Gap: {sectionY - bodyY:0.##}pt.");
        Assert.True(bodyY - tableY >= 32, $"Expected report body/table rhythm. Gap: {bodyY - tableY:0.##}pt.");
        Assert.Contains("0.118 0.251 0.686 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.937 0.965 1 rg", rawPdf, StringComparison.Ordinal);
        AssertNoSameBaselineTextCollisions(page, "report theme flow");
    }

    [Fact]
    public void PdfDocument_OptionsAppliedThemeRendersReusableDefaults() {
        var tableStyle = PdfTableStyles.Minimal();
        tableStyle.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(22);
        tableStyle.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(22);
        var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            }
            .ApplyTheme(new PdfTheme {
                TextStyle = new PdfTextStyle {
                    Font = PdfStandardFont.Helvetica,
                    FontSize = global::OfficeIMO.OfficeLength.Points(16),
                    Color = global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30)
                },
                ParagraphStyle = new PdfParagraphStyle {
                    FirstLineIndent = global::OfficeIMO.OfficeLength.Points(24),
                    SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
                },
                TableStyle = tableStyle
            });

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => {
                p.AddText("OptionsThemeFirst");
                p.AddLineBreak();
                p.AddText("OptionsThemeSecond");
            })
            .Table(new[] {
                new[] { "OptionsTable", "Value" },
                new[] { "Row", "1" }
            })
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        double pointSize = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Select(letter => letter.PointSize)
            .First();
        double firstX = FindWordStartX(page, "OptionsThemeFirst");
        double secondX = FindWordStartX(page, "OptionsThemeSecond");
        double tableX = FindWordStartX(page, "OptionsTable");
        string rawPdf = PdfTestContentText.ReadDecoded(bytes);

        Assert.InRange(pointSize, 15.5, 16.5);
        Assert.Contains("0.039 0.078 0.118 rg", rawPdf, StringComparison.Ordinal);
        Assert.True(firstX - secondX >= 22, $"Expected options theme paragraph style to indent only the first paragraph line. First x: {firstX:0.##}, second x: {secondX:0.##}.");
        Assert.True(tableX - 30 >= 20, $"Expected options theme table style padding to affect following tables. Table x: {tableX:0.##}.");
    }


}
